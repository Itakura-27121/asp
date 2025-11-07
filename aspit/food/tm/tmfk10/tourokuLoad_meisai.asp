<%@ Language=VBScript %>
<% Option Explicit %>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE (include_ajax.aspと個別INCLUDEを記載すること)
'************************************************************************
%>
<!--#INCLUDE FILE="../tmfk10/include_ajax.asp"-->
<%
Response.Clear()
'************************************************************************
'*  ファイル名  : tourokuLoad_meisai.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597)
'*              :              No.16_080 売上取込エラー改善（ﾌｰﾄﾞｱﾄﾞﾚｽ）(s-557) by 吉村み
'*              : Rev 17.6.26  No.16_077 売上取込エラー改善（POSCUBE) by 吉村み
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 19.10.31 No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加 by 吉村み
'*              : Rev 20.4.13  【保守】No.136 売上データ取込設定画面にてエラーが発生する件について by 松尾
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 21.11.2  No.215 スマレジとの売上連携対応（s-1091） by 西野
'*              : Rev 21.12.23 No.197 Okage株式会社との新規連携（s-1084）by 西野
'*              : Rev 22.6.14　V2A9-344 ASPIT管理画面のマルチブラウザ対応（s-1153） by 大隈
'*              : Rev 25.9.17 V2A9-1221 Airレジデータ（Airレジフォーマット対応）連携の件（s-1412） by 堺
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************

    Dim apstrMkdirPath      'mkdir を行った対象パス（実際に作ったときのみ設定）
    '--------------------------------------------------------
    ' セッションチェック
    '--------------------------------------------------------
    If Not(cfSessionCheck_t) Then
        Response.End
    End If

    '--------------------------------------------------------
    ' POSTされた値を取得
    '--------------------------------------------------------
    Set apRequestDataMap = New RequestDataMap
    agstrLogName                = apRequestDataMap.GetStr("strLogName")
    aplngCommitMode             = apRequestDataMap.GetLng("idCommitMode", 0)
    aplngPrevNextMode           = apRequestDataMap.GetLng("idPrevNextMode", 0)
    aplngSourceGamenNo          = apRequestDataMap.GetLng("idSourceGamenNo", 0)
    aplngCopyWithMode           = apRequestDataMap.GetLng("idCopyWithMode", 0)
    aplngGamenCountFromFirst    = apRequestDataMap.GetLng("idGamenCountFromFirst", 0)
    aplngKigyoCd                = apRequestDataMap.GetLng("idKigyoCd", 0)
    aplngTenpoCd                = apRequestDataMap.GetLng("idTenpoCd", 0)
    aplngPosType                = apRequestDataMap.GetLng("idPosType", -1)
    aplngPosType_Old            = apRequestDataMap.GetLng("idInitialPosType", aplngPosType)
    aplngKeiroCd                = apRequestDataMap.GetLng("idKeiroCd", 0)
    aplngKeiroCd_Old            = apRequestDataMap.GetLng("idInitialKeiroCd", aplngKeiroCd)
    aplngFollowZenten           = apRequestDataMap.GetLng("idFollowZenten", 0)
    aplngNewOrUpdMode           = apRequestDataMap.GetLng("idNewOrUpdMode", P_CON_DISPLAY_MODE_NEW)
    aplngJissekiDispCount       = apRequestDataMap.GetLng("idJissekiDispCount", 0)
    aplngUriageDispCount        = apRequestDataMap.GetLng("idUriageDispCount", 0)
    aplngNebikiDispCount        = apRequestDataMap.GetLng("idNebikiDispCount", 0)

    aplngZentenNextButton       = 0 '使いまわさない値
    aplngZentenCommitButton     = apRequestDataMap.GetLng("idZentenCommitButton", 0)

    apstrPosName                = apRequestDataMap.GetStrNullToDefault("idPosName", "")
    apstrWorkCreateDate         = apRequestDataMap.GetStrNullToDefault("idWorkCreateDate", cfSetDatetime())

    Call csCollectOperationLog("登録画面画面遷移…【初期表示(0)／次へ(1)／前へ(2)：" & aplngPrevNextMode & "】【元画面番号："& aplngSourceGamenNo & "】【最終確定未(0)／確定(1)：" & aplngCommitMode & "】")

    aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    Call csOutputLogDebug("MAIN(tourokuLoad_meisai.asp)", "agstrLogName:" & agstrLogName, agblnDebugMode)
    Call csOutputLogDebug("MAIN(tourokuLoad_meisai.asp)", "aplngCommitMode:" & aplngCommitMode, agblnDebugMode)
    Call csOutputLogDebug("MAIN(tourokuLoad_meisai.asp)", "aplngPrevNextMode:" & aplngPrevNextMode, agblnDebugMode)
    Call csOutputLogDebug("MAIN(tourokuLoad_meisai.asp)", "aplngSourceGamenNo:" & aplngSourceGamenNo, agblnDebugMode)
    Call csOutputLogDebug("MAIN(tourokuLoad_meisai.asp)", "aplngCopyWithMode:" & aplngCopyWithMode, agblnDebugMode)
    Call csOutputLogDebug("MAIN(tourokuLoad_meisai.asp)", "aplngKigyoCd:" & aplngKigyoCd, agblnDebugMode)
    Call csOutputLogDebug("MAIN(tourokuLoad_meisai.asp)", "aplngTenpoCd:" & aplngTenpoCd, agblnDebugMode)
    Call csOutputLogDebug("MAIN(tourokuLoad_meisai.asp)", "aplngPosType:" & aplngPosType, agblnDebugMode)
    Call csOutputLogDebug("MAIN(tourokuLoad_meisai.asp)", "apstrPosName:" & apstrPosName, agblnDebugMode)

    apstrSessionId  = session.SessionID
    apstrServerName = cfGetServerName()
    apstrMkdirPath  = ""
    '--------------------------------------------------
    ' DB接続
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    '--------------------------------------------------
    ' メインDB操作処理
    '--------------------------------------------------
    Call asMain_ManipurateDB()
    '--------------------------------------------------
    ' DB接続解除
    '--------------------------------------------------
    Call cfCloseDatabase
    
    '--------------------------------------------------
    '＊＊疎通用処理＊＊
    '--------------------------------------------------
    ' メインDB操作処理（DB接続も含めて内部で処理）
    Call asMain_SotsuOperation()


    '--------------------------------------------------
    ' DB接続（後処理用）
    '--------------------------------------------------
    If cfConnectDatabase = False Then
        Response.End
    End If
    '--------------------------------------------------
    ' メインDB操作処理（後処理）
    '--------------------------------------------------
    Call asMain_PostManipurateDB()
    '--------------------------------------------------
    ' DB接続解除（後処理用）
    '--------------------------------------------------
    Call cfCloseDatabase


    '--------------------------------------------------------
    ' 返却データ作成
    '--------------------------------------------------------
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"

    Call csOutputLogDebug("afUpdateWork_Input(tourokuLoad_meisai.asp)", "[DB処理の結果]aplngResultCode = " & aplngResultCode, agblnDebugMode)

    If aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL Then
        '通常時は共通部、固有部ともに生成
        If aplngCommitMode = P_CON_COMMIT_MODE_NORMAL Then
            '共通部の作成
            Call asCreateHtml_TourokuCommon()
            '固有部の作成
            Call asCreateHtml_TourokuUnique()
        End If
        '終了部の作成（通常、確定、削除ともに使用）
        Call asCreateHtml_MeisaiSearch_Success()
        Call csIncludeTenpo_tmfk10_SelectHeader_Param("idUsableTenpoNew", agblnDebugMode)
    Else
        Call asCreateHtml_MeisaiSearch_Error()
    End If
    Set apRequestDataMap = Nothing
    

Sub asMain_ManipurateDB()
'************************************************************************
'*  関数名      : asMain_ManipurateDB()
'*  機能概要    : DB操作に伴うメイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    
    If apblnIsError Then
        'エラー動作の確認
        aplngResultCode = G_CON_RESULT_CODE_NG
        Exit Sub
    End If

    aplngFollowZentenOrNot = 0
    aplngConfigZentenElse  = 0
    If aplngTenpoCd = 0 Then
        '全店設定の場合、削除できるか確認（全店準拠があれば削除できない）
        If Not(afCountTenpo_FollowZenten(aplngKigyoCd, aplngPosType)) Then
            Exit Sub
        End If
        '全店設定の場合、他に全店設定があるか確認（全店設定があれば、売上区分値引区分が削除できない）
        If Not(afCountTenpo_ConfigZentenElse(aplngKigyoCd, aplngPosType)) Then
            Exit Sub
        End If
    End If

        
    '--------------------------------------------------------
    ' １．ワークテーブルを作成
    '--------------------------------------------------------
    '初期表示の場合のみ
    If aplngSourceGamenNo = 0 Then
        '対象は「メイン（作成対象）」の企業CD、店舗CD、POS種別
        If afMakeWorkTable(aplngKigyoCd, aplngTenpoCd, aplngPosType) Then

        Else
            Exit Sub
        End If
    End If

    '--------------------------------------------------------
    ' ２．ワークテーブルを作成・更新（コピー新規時）
    '--------------------------------------------------------
    'コピー新規時で「次へ」のみ
    If aplngSourceGamenNo = P_CON_GAMEN_NO_2 And aplngPrevNextMode = 2 Then
        '対象は「メイン（作成対象）」の企業CD、店舗CD、POS種別
        aplngKigyoCdCopyWith = apRequestDataMap.GetLng("idUsableKigyoCopyWith", 0)
        aplngTenpoCdCopyWith = apRequestDataMap.GetLng("idUsableTenpoCopyWith", 0)
        Call csOutputLogDebug("asMain_ManipurateDB(tourokuLoad_meisai.asp)", "aplngKigyoCdCopyWith = " & aplngKigyoCdCopyWith, agblnDebugMode)
        Call csOutputLogDebug("asMain_ManipurateDB(tourokuLoad_meisai.asp)", "aplngTenpoCdCopyWith = " & aplngTenpoCdCopyWith, agblnDebugMode)

        'POS種別は同一
        aplngPosTypeCopyWith = aplngPosType

        If afMakeWorkTable(aplngKigyoCdCopyWith, aplngTenpoCdCopyWith, aplngPosTypeCopyWith) Then

            'コピー元のWORK作成後に、メインの「WORK」を再作成
            If Not afRemakeWorkTableCopyWith() Then
                Exit Sub
            End If

        Else
            Exit Sub
        End IF
    End If

    '--------------------------------------------------------
    ' ３．ワークテーブルを更新（画面入力をもとに更新）
    '--------------------------------------------------------
    If Not afUpdateWorkTables() Then
        Exit Sub
    End If    


    '--------------------------------------------------------
    ' ４．ワークテーブルのデータを再取得
    '--------------------------------------------------------
    If Not afGetWorkDataList() Then
        Exit Sub
    End If

    If apstrSourceId = "" And aplngDataCount = 0 Then
        Call csOutputLogDebug("asMain_ManipurateDB(tourokuLoad_meisai.asp)", "NODATA", agblnDebugMode)
        aplngResultCode = G_CON_RESULT_CODE_NO_DATA
    End If

    ' POS種別基本情報を取得
    If Not afGetPosTypeInformation() Then
        Exit Sub
    End If

    '新規でデータ無しの場合は、ResultCodeは「G_CON_RESULT_CODE_SUCCESSFUL」
    If aplngResultCode = G_CON_RESULT_CODE_NO_DATA And _
       aplngNextGamenNo = 1 And _
       aplngSourceGamenNo = 0 Then
        aplngResultCode = G_CON_RESULT_CODE_SUCCESSFUL
    End If

    '--------------------------------------------------------
    ' ５．基本情報整理
    '--------------------------------------------------------
    Call asMakeBaseInformation()

End Sub


Sub asMain_PostManipurateDB()
'************************************************************************
'*  関数名      : asMain_PostManipurateDB()
'*  機能概要    : DB操作に伴うメイン処理（後処理）
'*  引数        : 無し
'*  備考        : 疎通後に実施すべき内容（マスタの更新）はこちらで実施
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'************************************************************************

    '--------------------------------------------------------
    '※　マスタ更新、フォルダ作成
    '--------------------------------------------------------

    'CommitMode=1でマスタ更新確定モード（0はワークのみ更新）
    If aplngCommitMode = P_CON_COMMIT_MODE_COMMIT Then
        '経路の情報取得
        If Not afGetSelectedKeiro() Then
            Exit Sub
        End If
        'フォルダ作成処理
        If aplngPosType <> P_CON_POSTYPE_MANUAL Then 
            
            '速報フォルダ作成のとき速報を取り込む店舗か判断するためのフラグをセット
            If apstrSetKanri(P_CON_IDX_WORKKANRI_SOKUHOU) = "1" Then
                apblnUriageSokuhouTorikomiFlg = True
            Else
                apblnUriageSokuhouTorikomiFlg = False
            End If
            
            If Not afMakefolderJounalize() Then
                Exit Sub
            End If
        End If

        objConn.BeginTrans
        If Not afUpdateMasterJounalize() Then
            objConn.RollbackTrans
            Exit Sub
        End If
        objConn.CommitTrans
        
        '※マスタ更新の場合は、後続の処理は不要（画面ごとのデータ取得は不要）なのでSUBを抜ける
        Exit Sub
    End If

    'CommitMode=2で削除モード
    If aplngCommitMode = P_CON_COMMIT_MODE_DELETE Then
        '経路の情報取得
        If Not afGetSelectedKeiro() Then
            Exit Sub
        End If
        objConn.BeginTrans
        Dim aplngKeepAirTriq
        aplngKeepAirTriq = 0
        If Not afDeleteMasterJounalize(aplngKeepAirTriq) Then
            objConn.RollbackTrans
            Exit Sub
        End If
        objConn.CommitTrans
        
        '※マスタ更新の場合は、後続の処理は不要（画面ごとのデータ取得は不要）なのでSUBを抜ける
        Exit Sub
    End If


    '基本情報をもとに、各画面で必要な情報を設定
    '「表示する画面」により必要な情報
    Call csOutputLogDebug("asMain_ManipurateDB(tourokuLoad_meisai.asp)", "aplngNextGamenNo = " & aplngNextGamenNo, agblnDebugMode)
    Call csOutputLogDebug("asMain_ManipurateDB(tourokuLoad_meisai.asp)", "aplngSourceGamenNo = " & aplngSourceGamenNo, agblnDebugMode)

    '--------------------------------------------------------
    ' ６．画面表示用のデータ取得
    '--------------------------------------------------------
    Call asGetGamenInformations()
        

End Sub


Function afMakeWorkTable(byval vKigyoCd, byval vTenpoCd, byval vPosType)
'************************************************************************
'*  関数名      : afMakeWorkTable
'*  機能概要    : ワークテーブルの初期作成
'*  引数        : vKigyoCd：作成対象の企業CD
'*              : vTenpoCd：作成対象の店舗CD
'*              : vPosType：作成対象のPOS種別
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 「新規」「コピー元」どちらも使用するため、引数で対象を渡す
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xlngExistFuka
    xlngExistFuka = 1

    afMakeWorkTable = false

    '作成元のデータを探す
    If Not afGetMasterDataList(vKigyoCd, vTenpoCd, vPosType)  Then
        Exit Function
    End If
    If aplngMasterData.RecordCnt = 0 Then
        '「管理」だけのデータが無いか、探しに行く
        If Not afGetMasterDataListOnlyKanri(vKigyoCd, vTenpoCd, vPosType) Then
            Exit Function
        End If
        If aplngMasterData.RecordCnt <> 0 then
            '「管理」だけのデータあり
            xlngExistFuka = 0
        End If 
    End If

    'データ登録
    Call csOutputLogDebug("afMakeWorkTable(tourokuLoad_meisai.asp)", "aplngMasterData.RecordCnt：" & aplngMasterData.RecordCnt, agblnDebugMode)
    If aplngMasterData.RecordCnt <> 0 Then
        If Not afInsertWorkKanri_FromMaster(vKigyoCd, vTenpoCd, vPosType) Then
            Exit Function
        End If
        '元となるマスタの「付加」があるかないかで、処理分岐
        If xlngExistFuka = 1 Then
            If Not afInsertWorkFuka_FromMasterFuka(vKigyoCd, vTenpoCd, vPosType) Then
                Exit Function
            End If
        Else
            If Not afInsertWorkFuka_FromMasterKanri(vKigyoCd, vTenpoCd, vPosType) Then
                Exit Function
            End If
        End if 
        If Not afInsertWorkTaxType_FromMaster(vKigyoCd, vTenpoCd, vPosType) Then
            Exit Function
        End If
    Else
        '空データ登録（完全新規用）
        If Not afInsertWorkKanri_Blank() Then
            Exit Function
        End If
        If Not afInsertWorkFuka_Blank() Then
            Exit Function
        End If
    End If

    afMakeWorkTable = true

End Function


Function afRemakeWorkTableCopyWith()
'************************************************************************
'*  関数名      : afRemakeWorkTableCopyWith
'*  機能概要    : コピー元のWORKからメインのWORKテーブル再作成
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    afRemakeWorkTableCopyWith = false 

    '----各WORKテーブルを作成していく----
    '※管理、付加は「１：１」のためUPDATE
    '　売上区分、売上区分連携（値引も同様）は、「Ｎ：Ｎ」のためDELETE、INSERT

    '管理
    If Not afUpdateWorkKanri_CopyWith() Then
        Exit Function
    End If

    '付加
    If Not afUpdateWorkFuka_CopyWith() Then
        Exit Function
    End If

    '売上区分
    'それぞれ「コピー元」は「WM」ではなく「M」から取得
    If Not afDeleteWorkUriageKubunJounalize() Then
        Exit Function
    End If
    If Not afInsertWorkUriageKubunJounalizeCopyWith() Then
        Exit Function
    End If

    '値引区分
    'それぞれ「コピー元」は「WM」ではなく「M」から取得
    If Not afDeleteWorkNebikiKubunJounalize() Then
        Exit Function
    End If
    If Not afInsertWorkNebikiKubunJounalizeCopyWith() Then
        Exit Function
    End If

    '税種類
    'それぞれ「コピー元」は「WM」ではなく「M」から取得
    If Not afDeleteWorkTaxTypeJounalize() Then
        Exit Function
    End If
    If Not afInsertWorkTaxTypeJounalizeCopyWith() Then
        Exit Function
    End If

    afRemakeWorkTableCopyWith = true

End Function


Function afUpdateWorkTables()
'************************************************************************
'*  関数名      : afUpdateWorkTables
'*  機能概要    : 各ワークテーブルの更新（SELECT、DELETE、INSERTの順）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : ワークテーブルは出来上がっている前提
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    afUpdateWorkTables = false

    '「ワーク」からデータ取得、更新（SELECT,DELETE,INSERT）
    'SELECT
    If Not afGetWorkKanri() Then
        Exit Function
    End If
    If Not afGetWorkFuka() Then
        Exit Function
    End If
        
    'DELETE
    If Not afDeleteWorkKanri() Then
        Exit Function
    End If
    If Not afDeleteWorkFuka() Then
        Exit Function
    End If

    '画面６からの場合、経路情報取得（ワーク作成に必要）
    If aplngSourceGamenNo = P_CON_GAMEN_NO_6 Then
        '経路取得
        '経路CDはもってきていないので、先にいったん取る
        aplngKeiroCd = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_KEIROCD, 0)
        If Not afGetSelectedKeiro() Then
            Exit Function
        End If
    End If

    '画面の更新内容を反映
    asSetWorkKanriJounalize()

    'INSERT
    If Not afInsertWorkKanri_FromWork() Then
        Exit Function
    End If
    If Not afInsertWorkFuka_FromWork() Then
        Exit Function
    End If

    '売上区分の処理
    If aplngSourceGamenNo = P_CON_GAMEN_NO_7 Then
        If Not afDeleteWorkUriageKubunJounalize() Then
            Exit Function
        End If
        If Not afInsertWorkUriageKubunJounalize() Then
            Exit Function
        End If
    End If

    '値引区分の処理
    If aplngSourceGamenNo = P_CON_GAMEN_NO_8 Then
        If Not afDeleteWorkNebikiKubunJounalize() Then
            Exit Function
        End If
        If Not afInsertWorkNebikiKubunJounalize() Then
            Exit Function
        End If
    End If

    '税種類の処理
    If aplngSourceGamenNo = P_CON_GAMEN_NO_9 Then
        If Not afDeleteWorkTaxTypeJounalize() Then
            Exit Function
        End If
        If Not afInsertWorkTaxTypeJounalize() Then
            Exit Function
        End If
    End If

    afUpdateWorkTables = true

End Function

Sub asGetGamenInformations()
'************************************************************************
'*  関数名      : asGetGamenInformations
'*  機能概要    : マスタのデータ取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************

    '--------------------------------------------------------
    '「１（新規作成）の画面」表示時
    '--------------------------------------------------------
    If aplngNextGamenNo = P_CON_GAMEN_NO_1 Then
        '売上実績、売上区分、値引区分の画面表示回数クリア
        aplngJissekiDispCount = 0
        aplngUriageDispCount = 0
        aplngNebikiDispCount = 0
        '選択対象企業、店舗、メーカー、機種名を取得（フォーマットは取得済み）
        If Not afGetUsableKigyo() Then
            Exit Sub
        End If
        If aplngKigyoCd <> 0 Then
            If Not afGetUsableTenpo() Then
                Exit Sub
            End If
        Else
            apUsableTenpoCount = 0
        End If
        If Not afGetUsableMaker() Then
            Exit Sub
        End If
        If Not afGetUsableFormatWithMaker(aplngMakerCd) Then
            Exit Sub
        End If
        If aplngTenpoCd <> 0 Then
            '全店設定のときは、POS機種名は取りにいかない
            If Not afGetUsablePosName_WithMaker(aplngMakerCd) Then
                Exit Sub
            End If
        End If

        '全店設定の有無
        If Not afGetZentenInformation() Then
            Exit Sub
        End If
    End If

    '--------------------------------------------------------
    '「１（新規作成）の画面」から次の画面へいく時
    '--------------------------------------------------------
    If aplngSourceGamenNo = P_CON_GAMEN_NO_1 Then
        '売上区分、値引区分のDB整理
        Call asMakeUriageNebikiWork()
    End If

    '--------------------------------------------------------
    '「２（コピー元選択）の画面」表示時
    '--------------------------------------------------------
    If aplngNextGamenNo = P_CON_GAMEN_NO_2 Then
        '選択対象企業、店舗

        If Not afGetUsableKigyo() Then
            Exit Sub
        End If
        If Not afGetUsableTenpo_CopyWith() Then
            Exit Sub
        End If
    End If

    '--------------------------------------------------------
    '「３（経路）の画面」表示時
    '選択可能経路情報取得
    '経路選択済みの場合は、その詳細情報を取得
    '--------------------------------------------------------
    If aplngNextGamenNo = P_CON_GAMEN_NO_3 Then
        If Not afGetUsableKeiro() Then
            Exit Sub
        End If
        If aplngKeiroCd <> 0 Then
            If Not afGetSelectedKeiro() Then
                Exit Sub
            End If
        End If
    End If

    '--------------------------------------------------------
    '「４（売上実績取込）の画面）」表示時
    '売上実績取込情報、帳票相関の取得
    '--------------------------------------------------------
    If aplngNextGamenNo = P_CON_GAMEN_NO_4 Then
        aplngJissekiDispCount = aplngJissekiDispCount + 1
        If Not afGetTorikomiInfoJisseki() Then
            Exit Sub
        End If
        If Not afGetJissekiChohyoSoukan() Then
            Exit Sub
        End If
    End If

    '--------------------------------------------------------
    '「５（マスタ取込）の画面）」表示時
    '売上実績取込情報、帳票相関の取得
    '--------------------------------------------------------
    If aplngNextGamenNo = P_CON_GAMEN_NO_5 Then
        If Not afGetTorikomiInfoMaster() Then
            Exit Sub
        End If
    End If

    '--------------------------------------------------------
    '「６（詳細設定）の画面）」表示時
    '詳細設定情報取得
    '--------------------------------------------------------
    If aplngNextGamenNo = P_CON_GAMEN_NO_6 Then
        If Not afGetTorikomiInfoDetail() Then
            Exit Sub
        End If

        '端末番号重複チェック（表示時点の端末番号）
        aplngValidateTanmatsuNo = 0
        Select Case aplngPosType
            Case P_CON_POSTYPE_CXD, P_CON_POSTYPE_SHARP, P_CON_POSTYPE_FOODADDRESS, P_CON_POSTYPE_DEJIJAPAN
                aplngValidateTanmatsuNo = afValidateTanmatsuNoJounalize(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_POSKIGYOCD, 0), apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TANMATSU_NO, 0))
            Case P_CON_POSTYPE_AIRREG
                aplngValidateTanmatsuNo = afValidatePosKigyoCdTanmatsuNo(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_POSKIGYOCD, 0), apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TANMATSU_NO, 0))
        End Select
    End If

    '--------------------------------------------------------
    '売上区分関連情報取得
    '--------------------------------------------------------
    '「７（売上区分設定）の画面」表示時
    If aplngNextGamenNo = P_CON_GAMEN_NO_7 Then
        '売上区分画面表示回数カウント
        aplngUriageDispCount = aplngUriageDispCount + 1
        If Not afGetTicketInformation() Then
            Exit Sub
        End If
        If Not afGetUriageKubunInformation() Then
            Exit Sub
        End If
        If Not afGetUriageRenkeiInformation() Then
            Exit Sub
        End If
        If Not afGetUriageKubunAndRenkei() Then
            Exit Sub
        End If
    End If

    '--------------------------------------------------------
    '値引区分関連情報取得
    '--------------------------------------------------------
    '「８（値引区分設定）の画面」表示時
    If aplngNextGamenNo = P_CON_GAMEN_NO_8 Then
        '値引区分画面表示回数カウント
        aplngNebikiDispCount = aplngNebikiDispCount + 1
        If Not afGetTicketInformation() Then
            Exit Sub
        End If
        If Not afGetNebikiKubunInformation() Then
            Exit Sub
        End If
        If Not afGetNebikiRenkeiInformation() Then
            Exit Sub
        End If
        If Not afGetNebikiKubunAndRenkei() Then
            Exit Sub
        End If
    End If

    '--------------------------------------------------------
    '税種類関連情報取得
    '--------------------------------------------------------
    '「９（税種類設定）の画面」表示時
    If aplngNextGamenNo = P_CON_GAMEN_NO_9 Then
        If Not afGetTaxTypeInformation() Then
            Exit Sub
        End If
    End If

End Sub


Sub asMain_SotsuOperation()
'************************************************************************
'*  関数名      : asMain_SotsuOperation
'*  機能概要    : 疎通メイン処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    '削除時は、疎通処理が一切必要ないため、即時終了
    If aplngCommitMode = P_CON_COMMIT_MODE_DELETE Then
        Exit Sub
    End If

    '実際の疎通処理をやるのは以下の２パターン
    '・「画面３（疎通）」から「次へ」行った場合
    '・「画面１（基本）」で「全店準拠の確定」ボタンを押下した場合
    If (aplngSourceGamenNo = P_CON_GAMEN_NO_3 And aplngPrevNextMode = 2) Or _
       (aplngSourceGamenNo = P_CON_GAMEN_NO_1 And aplngZentenCommitButton = 1) Then
        ' DB接続（疎通用）
        If Not cfConnectDatabase Then
            Response.End
        End If

        '疎通事前処理
        If Not afRunPreProccssingSotsu() Then
            ' DB接続解除（エラー時）
            cfCloseDatabase
            Exit Sub
        End If

        ' DB接続解除
        'バッチ実行時はいったんバッチ側にDBのアクセス権を渡す必要があるため、DBは切っておく
        Call cfCloseDatabase

        'バッチ実施
        If aplngRunSotsu = P_CON_SOTSU_NEED Then
            If Not afExecuteSotsuBatch() Then
                Exit Sub
            End If

        End If
    End If

    '実行結果取得
    ' DB接続（疎通用）
    If cfConnectDatabase = False Then
        Response.End
    End If

    '※必須取得：疎通結果情報取得
    If aplngKeiroCd <> 0 Then
        If Not afGetSelectedKeiro() Then
            Call cfCloseDatabase
            Exit Sub
        End If
        If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_CONFIG, 0)) = P_CON_CONFIG_BY_KIGYO Then
            If Not afGetSotsuResult_ByKigyo() Then
                ' DB接続解除（エラー時）
                Call cfCloseDatabase
                Exit Sub
            End If
        Else
            If Not afGetSotsuResult() Then
                ' DB接続解除（エラー時）
                Call cfCloseDatabase
                Exit Sub
            End If
        End If
        Call asSetSotsuResult()
    End If

    If aplngNewOrUpdMode = P_CON_DISPLAY_MODE_UPDATE And apstrSotsuResultName = "" Then
        '更新モードで疎通状態が空白の場合、一覧検索結果から疎通状態を補完
        Select Case aplngNextGamenNo
            Case P_CON_GAMEN_NO_1, P_CON_GAMEN_NO_2, P_CON_GAMEN_NO_3
                'ただし、実施は画面１，２，３の表示時のみ（それ以外は疎通を通っているので、疎通結果が必須）
                Call asSetSotsuStatus_BeforeSotsu() 
            End Select
    End If

    ' DB接続解除
    Call cfCloseDatabase

End Sub


Function afRunPreProccssingSotsu() 
'************************************************************************
'*  関数名      : afRunPreProccssingSotsu
'*  機能概要    : 疎通事前処理
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    afRunPreProccssingSotsu = false

    '経路取得
    If Not afGetSelectedKeiro() Then
        Exit Function
    End If
    'ワーク付加取得（再取得して画面からの更新後の情報を取る）
    If Not afGetWorkFuka() Then
        Exit Function
    End If

    '疎通実施有無確認
    If Not afCheckSotsuRunOrNot() Then
        Exit Function
    End If

    '事前の疎通情報削除（同一SESSION）
    If Not afDeleteSotsuOldInformation() Then
        Exit Function
    End If

    '疎通初期データ作成
    If Not afInsertSotsuBaseInformation() Then
        Exit Function
    End If

    afRunPreProccssingSotsu = true

End Function

Function afExecuteSotsuBatch()
'************************************************************************
'*  関数名      : afExecuteSotsuBatch
'*  機能概要    : 疎通実処理（疎通バッチの起動）
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    afExecuteSotsuBatch = false

    Dim wshShell		'オブジェクト
    Dim apstrCommand

    apstrCommand = ""
    apstrCommand = apstrCommand & SERVER_EXEPATH & "BATCH/TWP380/TWP380.exe "
    apstrCommand = apstrCommand & apstrSessionId
	apstrCommand = apstrCommand & " """ & apstrWorkCreateDate & """"
	apstrCommand = apstrCommand & " " & apstrServerName

    Call csOutputLogDebug("afExecuteSotsuBatch(tourokuLoad_meisai.asp)", "疎通処理開始：コマンド…" & apstrCommand, agblnDebugMode)

	Set wshShell = Server.CreateObject("WScript.Shell")
	
	'バッチ起動
    Dim vret
    vret = wshShell.Run(apstrCommand, 0, true) 
    Call csOutputLogDebug("afExecuteSotsuBatch(tourokuLoad_meisai.asp)", "疎通結果：WSHのリターンステータス…" & vret, agblnDebugMode)
		
	Set wshShell = Nothing

    afExecuteSotsuBatch = true
End Function

Function afGetMasterDataList(byval vKigyoCd, byval vTenpoCd, byval vPosType)
'************************************************************************
'*  関数名      : afGetMasterDataList
'*  機能概要    : マスタのデータ取得
'*  引数        : vKigyoCd：取得対象の企業CD
'*              : vTenpoCd：取得対象の店舗CD
'*              : vPosType：取得対象のPOS種別
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    
    afGetMasterDataList = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT TOP 1"
    '----「基本情報」として共通部に出すもの----
    '※WORK特有の項目も、ワークとマスタで差異をなくすためつけておく
    xSql = xSql & "   '' AS SessionID"
    xSql = xSql & "   , '' AS 作成日時"
    xSql = xSql & "   , '' AS サーバー名"
    xSql = xSql & "   , TBL_付加.[企業CD]"
    xSql = xSql & "   , TBL_付加.[店舗CD]"
    xSql = xSql & "   , TBL_付加.[POS種別]"
    xSql = xSql & "   , TBL_付加.[ﾒｰｶｰCD]"
    xSql = xSql & "   , TBL_付加.[POS機種名]"
    xSql = xSql & "   , TBL_付加.[経路CD]"
    xSql = xSql & "   , M_企業.[企業名称]"
    xSql = xSql & "   , M_店舗.[店舗名称]"
    xSql = xSql & "   , TBL_FMT.[ﾌｫｰﾏｯﾄ名称]"
    xSql = xSql & "   , '' AS [ﾒｰｶｰ名称]"
    xSql = xSql & "   , '' AS [経路名称] "

    '----「売上ﾃﾞｰﾀ取込管理」を中心に、各画面固有に出すもの----
    xSql = xSql & "  , ISNULL(TBL_管理.[企業CD], 0)                      AS 管理_企業CD "
    xSql = xSql & "  , ISNULL(TBL_管理.[店舗CD], 0)                      AS 管理_店舗CD "
    xSql = xSql & "  , ISNULL(TBL_管理.[POS種別], 0)                     AS 管理_POS種別 "
    xSql = xSql & "  , ISNULL(TBL_管理.[端末番号], '')                   AS 管理_端末番号 "
    xSql = xSql & "  , ISNULL(TBL_管理.[POS企業CD], 0)                   AS 管理_POS企業CD "
    xSql = xSql & "  , ISNULL(TBL_管理.[値引区分ﾏｽﾀ取込ﾌﾗｸﾞ], 0)         AS 管理_値引区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[売上区分ﾏｽﾀ取込ﾌﾗｸﾞ], 0)         AS 管理_売上区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ], 0)             AS 管理_ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ], 0)         AS 管理_ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層ﾏｽﾀ取込ﾌﾗｸﾞ], 0)             AS 管理_客層ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ], 0)       AS 管理_ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰ別税ﾌﾗｸﾞ], 0)                AS 管理_ﾒﾆｭｰ別税ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ], 0)          AS 管理_ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別税抜ﾌﾗｸﾞ], 0)              AS 管理_時間別税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別単品値引ﾌﾗｸﾞ], 0)          AS 管理_時間別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別席料ﾌﾗｸﾞ], 0)              AS 管理_時間別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ], 0)           AS 管理_時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別値引ﾌﾗｸﾞ], 0)              AS 管理_時間別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層別税ﾌﾗｸﾞ], 0)                AS 管理_客層別税ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層別単品値引ﾌﾗｸﾞ], 0)          AS 管理_客層別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層別席料ﾌﾗｸﾞ], 0)              AS 管理_客層別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ], 0)           AS 管理_客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層別値引ﾌﾗｸﾞ], 0)              AS 管理_客層別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾁｹｯﾄ税抜ﾌﾗｸﾞ], 0)                AS 管理_ﾁｹｯﾄ税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[個別取込ﾌﾗｸﾞ], 0)                AS 管理_個別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[個別企業受信ﾊﾟｽ], '')            AS 管理_個別企業受信ﾊﾟｽ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾃﾝﾎﾟｽﾌﾗｸﾞ], 0)                   AS 管理_ﾃﾝﾎﾟｽﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[NECACT部門使用区分], 0)          AS 管理_NECACT部門使用区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ], 0)          AS 管理_時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[INOUT取込ﾌﾗｸﾞ], 0)               AS 管理_INOUT取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD], 0)              AS 管理_ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD], 0)          AS 管理_ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称], '')       AS 管理_ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称 "
    xSql = xSql & "  , ISNULL(TBL_管理.[営業日合算ﾌﾗｸﾞ], 0)              AS 管理_営業日合算ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[店舗ﾒﾆｭｰ取込方法], 0)            AS 管理_店舗ﾒﾆｭｰ取込方法 "
    xSql = xSql & "  , ISNULL(TBL_管理.[個別結果送信ﾒｰﾙｱﾄﾞﾚｽ], '')       AS 管理_個別結果送信ﾒｰﾙｱﾄﾞﾚｽ "
    xSql = xSql & "  , ISNULL(TBL_管理.[上書ﾌﾗｸﾞ], 0)                    AS 管理_上書ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ], 0)             AS 管理_ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[NEC合計値引401取込ﾌﾗｸﾞ], 0)      AS 管理_NEC合計値引401取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別取込ﾌﾗｸﾞ], 0)              AS 管理_時間別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰ別取込ﾌﾗｸﾞ], 0)              AS 管理_ﾒﾆｭｰ別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層別取込ﾌﾗｸﾞ], 0)              AS 管理_客層別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[券売機設置台数], 0)              AS 管理_券売機設置台数 "
    xSql = xSql & "  , ISNULL(TBL_管理.[営業開始時刻], '')               AS 管理_営業開始時刻 "
    xSql = xSql & "  , ISNULL(TBL_管理.[営業時刻区分], 0)                AS 管理_営業時刻区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰCD取得元区分], 0)            AS 管理_ﾒﾆｭｰCD取得元区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[ｻｰﾊﾞ優先ﾌﾗｸﾞ], 0)                AS 管理_ｻｰﾊﾞ優先ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[TECﾌﾘｰ1集計区分], 0)             AS 管理_TECﾌﾘｰ1集計区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[TECﾌﾘｰ2集計区分], 0)             AS 管理_TECﾌﾘｰ2集計区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[TECﾌﾘｰ3集計区分], 0)             AS 管理_TECﾌﾘｰ3集計区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[TECﾒﾆｭｰ別ﾌﾘｰ集計区分], 0)        AS 管理_TECﾒﾆｭｰ別ﾌﾘｰ集計区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[TEC売上税抜計算], 0)             AS 管理_TEC売上税抜計算 "
    xSql = xSql & "  , ISNULL(TBL_管理.[TEC売上税抜計算端数処理区分], 1) AS 管理_TEC売上税抜計算端数処理区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[poscube軽減税率対応ﾌﾗｸﾞ], 0)     AS 管理_poscube軽減税率対応ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[項目説明], '')                   AS 管理_項目説明 "
    xSql = xSql & "  , ''                                                AS 付加_集信終了日 "
    xSql = xSql & "  , ''                                                AS 付加_店舗説明 "
    xSql = xSql & "  , ISNULL(TBL_付加.[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系], 0)       AS 付加_ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系 "
    xSql = xSql & "  , ISNULL(TBL_付加.[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称], 0)       AS 付加_ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称 "
    xSql = xSql & "  , ISNULL(TBL_付加.[ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価], 0)           AS 付加_ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価 "
    xSql = xSql & "  , ISNULL(TBL_付加.[税種類設定ﾌﾗｸﾞ], 0)              AS 付加_税種類設定ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_付加.[新税種類開始日], '9999/99/99')   AS 付加_新税種類開始日 "
    xSql = xSql & "  , ISNULL(TBL_管理.[売上日判断基準日時], 0)          AS 管理_売上日判断基準日時 "
    xSql = xSql & "  , ISNULL(TBL_管理.[売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ], 0)         AS 管理_売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ], 0)       AS 管理_ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[日報単品値割引ﾌﾗｸﾞ], 0)         AS 管理_日報単品値割引ﾌﾗｸﾞ "
    xSql = xSql & " FROM [M_売上ﾃﾞｰﾀ取込管理_付加情報] TBL_付加 WITH(NOLOCK) "
    xSql = xSql & "   LEFT JOIN " & afGetSqlKanriByPosType(vPosType) & " TBL_管理 "
    xSql = xSql & "     ON TBL_付加.企業CD = TBL_管理.企業CD "
    xSql = xSql & "   LEFT JOIN M_企業 WITH(NOLOCK) "
    xSql = xSql & "     ON TBL_付加.企業CD = M_企業.企業CD "
    xSql = xSql & "   LEFT JOIN M_店舗 WITH(NOLOCK) "
    xSql = xSql & "     ON TBL_付加.企業CD = M_店舗.企業CD "
    xSql = xSql & "     AND TBL_付加.店舗CD = M_店舗.店舗CD "
    xSql = xSql & "   LEFT JOIN MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ TBL_FMT WITH(NOLOCK) "
    xSql = xSql & "     ON TBL_付加.POS種別 = TBL_FMT.POS種別 "
    xSql = xSql & "   LEFT JOIN MNT_売上ﾃﾞｰﾀ取込POSﾒｰｶｰ TBL_ﾒｰｶｰ WITH(NOLOCK) "
    xSql = xSql & "     ON TBL_付加.ﾒｰｶｰCD = TBL_ﾒｰｶｰ.ﾒｰｶｰCD "
    xSql = xSql & "   LEFT JOIN MNT_売上ﾃﾞｰﾀ取込集信経路 TBL_経路 WITH(NOLOCK) "
    xSql = xSql & "     ON TBL_付加.経路CD = TBL_経路.経路CD "
    xSql = xSql & " WHERE"
    xSql = xSql & "       TBL_付加.[企業CD] = ? "
    xSql = xSql & "   AND TBL_付加.[店舗CD] = ? "
    xSql = xSql & "   AND TBL_付加.[POS種別] = ? "
    xSql = xSql & "   AND TBL_管理.[店舗CD] IN (0, ?) "
    xSql = xSql & " ORDER BY"
    xSql = xSql & "   TBL_管理.店舗CD DESC"             '自企業がある場合は、自企業をとってくるため、DESC

    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(vTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(vPosType, 2, 0)      'POS種別, numeric(2, 0)
    Call xParameterList.AddNumeric(vTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    Set aplngMasterData = cfSelectArrayData(xSql, xParameterList, "afGetMasterDataList(tourokuLoad_meisai.asp)")

    Select Case aplngMasterData.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If aplngMasterData.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetMasterDataList = True
    
End Function


Function afGetMasterDataListOnlyKanri(byval vKigyoCd, byval vTenpoCd, byval vPosType)
'************************************************************************
'*  関数名      : afGetMasterDataListOnlyKanri
'*  機能概要    : マスタのデータ取得（管理テーブルしかデータがない想定）
'*  引数        : vKigyoCd：取得対象の企業CD
'*              : vTenpoCd：取得対象の店舗CD
'*              : vPosType：取得対象のPOS種別
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    
    afGetMasterDataListOnlyKanri = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT TOP 1"
    '----「基本情報」として共通部に出すもの----
    '※WORK特有の項目も、ワークとマスタで差異をなくすためつけておく
    xSql = xSql & "   '' AS SessionID"
    xSql = xSql & "   , '' AS 作成日時"
    xSql = xSql & "   , '' AS サーバー名"
    xSql = xSql & "   , TBL_管理.[企業CD]"
    xSql = xSql & "   , TBL_管理.[店舗CD]"
    xSql = xSql & "   , TBL_管理.[POS種別]"
    xSql = xSql & "   , '' AS [ﾒｰｶｰCD]"
    xSql = xSql & "   , '' AS [POS機種名]"
    xSql = xSql & "   , '' AS [経路CD]"
    xSql = xSql & "   , M_企業.[企業名称]"
    xSql = xSql & "   , M_店舗.[店舗名称]"
    xSql = xSql & "   , TBL_FMT.[ﾌｫｰﾏｯﾄ名称]"
    xSql = xSql & "   , '' AS [ﾒｰｶｰ名称]"
    xSql = xSql & "   , '' AS [経路名称] "

    '----「売上ﾃﾞｰﾀ取込管理」を中心に、各画面固有に出すもの----
    xSql = xSql & "  , ISNULL(TBL_管理.[企業CD], 0)                      AS 管理_企業CD "
    xSql = xSql & "  , ISNULL(TBL_管理.[店舗CD], 0)                      AS 管理_店舗CD "
    xSql = xSql & "  , ISNULL(TBL_管理.[POS種別], 0)                     AS 管理_POS種別 "
    xSql = xSql & "  , ISNULL(TBL_管理.[端末番号], '')                   AS 管理_端末番号 "
    xSql = xSql & "  , ISNULL(TBL_管理.[POS企業CD], 0)                   AS 管理_POS企業CD "
    xSql = xSql & "  , ISNULL(TBL_管理.[値引区分ﾏｽﾀ取込ﾌﾗｸﾞ], 0)         AS 管理_値引区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[売上区分ﾏｽﾀ取込ﾌﾗｸﾞ], 0)         AS 管理_売上区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ], 0)             AS 管理_ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ], 0)         AS 管理_ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層ﾏｽﾀ取込ﾌﾗｸﾞ], 0)             AS 管理_客層ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ], 0)       AS 管理_ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰ別税ﾌﾗｸﾞ], 0)                AS 管理_ﾒﾆｭｰ別税ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ], 0)          AS 管理_ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別税抜ﾌﾗｸﾞ], 0)              AS 管理_時間別税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別単品値引ﾌﾗｸﾞ], 0)          AS 管理_時間別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別席料ﾌﾗｸﾞ], 0)              AS 管理_時間別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ], 0)           AS 管理_時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別値引ﾌﾗｸﾞ], 0)              AS 管理_時間別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層別税ﾌﾗｸﾞ], 0)                AS 管理_客層別税ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層別単品値引ﾌﾗｸﾞ], 0)          AS 管理_客層別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層別席料ﾌﾗｸﾞ], 0)              AS 管理_客層別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ], 0)           AS 管理_客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層別値引ﾌﾗｸﾞ], 0)              AS 管理_客層別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾁｹｯﾄ税抜ﾌﾗｸﾞ], 0)                AS 管理_ﾁｹｯﾄ税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[個別取込ﾌﾗｸﾞ], 0)                AS 管理_個別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[個別企業受信ﾊﾟｽ], '')            AS 管理_個別企業受信ﾊﾟｽ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾃﾝﾎﾟｽﾌﾗｸﾞ], 0)                   AS 管理_ﾃﾝﾎﾟｽﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[NECACT部門使用区分], 0)          AS 管理_NECACT部門使用区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ], 0)          AS 管理_時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[INOUT取込ﾌﾗｸﾞ], 0)               AS 管理_INOUT取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD], 0)              AS 管理_ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD], 0)          AS 管理_ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称], '')       AS 管理_ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称 "
    xSql = xSql & "  , ISNULL(TBL_管理.[営業日合算ﾌﾗｸﾞ], 0)              AS 管理_営業日合算ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[店舗ﾒﾆｭｰ取込方法], 0)            AS 管理_店舗ﾒﾆｭｰ取込方法 "
    xSql = xSql & "  , ISNULL(TBL_管理.[個別結果送信ﾒｰﾙｱﾄﾞﾚｽ], '')       AS 管理_個別結果送信ﾒｰﾙｱﾄﾞﾚｽ "
    xSql = xSql & "  , ISNULL(TBL_管理.[上書ﾌﾗｸﾞ], 0)                    AS 管理_上書ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ], 0)             AS 管理_ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[NEC合計値引401取込ﾌﾗｸﾞ], 0)      AS 管理_NEC合計値引401取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別取込ﾌﾗｸﾞ], 0)              AS 管理_時間別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰ別取込ﾌﾗｸﾞ], 0)              AS 管理_ﾒﾆｭｰ別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層別取込ﾌﾗｸﾞ], 0)              AS 管理_客層別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[券売機設置台数], 0)              AS 管理_券売機設置台数 "
    xSql = xSql & "  , ISNULL(TBL_管理.[営業開始時刻], '')               AS 管理_営業開始時刻 "
    xSql = xSql & "  , ISNULL(TBL_管理.[営業時刻区分], 0)                AS 管理_営業時刻区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰCD取得元区分], 0)            AS 管理_ﾒﾆｭｰCD取得元区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[ｻｰﾊﾞ優先ﾌﾗｸﾞ], 0)                AS 管理_ｻｰﾊﾞ優先ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[TECﾌﾘｰ1集計区分], 0)             AS 管理_TECﾌﾘｰ1集計区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[TECﾌﾘｰ2集計区分], 0)             AS 管理_TECﾌﾘｰ2集計区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[TECﾌﾘｰ3集計区分], 0)             AS 管理_TECﾌﾘｰ3集計区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[TECﾒﾆｭｰ別ﾌﾘｰ集計区分], 0)        AS 管理_TECﾒﾆｭｰ別ﾌﾘｰ集計区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[TEC売上税抜計算], 0)             AS 管理_TEC売上税抜計算 "
    xSql = xSql & "  , ISNULL(TBL_管理.[TEC売上税抜計算端数処理区分], 1) AS 管理_TEC売上税抜計算端数処理区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[poscube軽減税率対応ﾌﾗｸﾞ], 0)     AS 管理_poscube軽減税率対応ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[項目説明], '')                   AS 管理_項目説明 "
    xSql = xSql & "  , ''                                                AS 付加_集信終了日 "
    xSql = xSql & "  , ''                                                AS 付加_店舗説明 "
    xSql = xSql & "  , ISNULL(TBL_管理.[売上日判断基準日時], 0)          AS 管理_売上日判断基準日時 "
    xSql = xSql & "  , ISNULL(TBL_管理.[売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ], 0)         AS 管理_売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ " 
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ], 0)       AS 管理_ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ " 
    xSql = xSql & "  , ISNULL(TBL_管理.[日報単品値割引ﾌﾗｸﾞ], 0)         AS 管理_日報単品値割引ﾌﾗｸﾞ "

    xSql = xSql & " FROM " & afGetSqlKanriByPosType(vPosType) & " TBL_管理 "
    xSql = xSql & "   LEFT JOIN M_企業 WITH(NOLOCK) "
    xSql = xSql & "     ON TBL_管理.企業CD = M_企業.企業CD "
    xSql = xSql & "   LEFT JOIN M_店舗 WITH(NOLOCK) "
    xSql = xSql & "     ON TBL_管理.企業CD = M_店舗.企業CD "
    xSql = xSql & "     AND TBL_管理.店舗CD = M_店舗.店舗CD "
    xSql = xSql & "   LEFT JOIN MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ TBL_FMT WITH(NOLOCK) "
    xSql = xSql & "     ON TBL_管理.POS種別 = TBL_FMT.POS種別 "
    xSql = xSql & " WHERE"
    xSql = xSql & "       TBL_管理.[企業CD] = ? "
    xSql = xSql & "   AND TBL_管理.[店舗CD] = ? "
    xSql = xSql & "   AND TBL_管理.[POS種別] = ? "
    xSql = xSql & " ORDER BY"
    xSql = xSql & "   TBL_管理.店舗CD DESC"                                 '自企業がある場合は、自企業をとってくるため、DESC

    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(vTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(vPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    Set aplngMasterData = cfSelectArrayData(xSql, xParameterList, "afGetMasterDataListOnlyKanri(tourokuLoad_meisai.asp)")

    Select Case aplngMasterData.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If aplngMasterData.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetMasterDataListOnlyKanri = True
    
End Function



Function afUpdateWorkKanri_CopyWith()
'************************************************************************
'*  関数名      : afUpdateWorkKanri_CopyWith
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 【修正POINT：実績項目追加】
'*                【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afUpdateWorkKanri_CopyWith = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE WM_売上ﾃﾞｰﾀ取込管理 SET "
    '端末番号はコピー不可（かぶってはいけないもの）

    'POS企業CDは、企業が同一の場合のみコピー(Airレジは対象外)
    If (aplngKigyoCdCopyWith = aplngKigyoCd And aplngPosTypeCopyWith <> P_CON_POSTYPE_AIRREG) Then
        xSql = xSql & "      POS企業CD                = TBL_COPY.POS企業CD       ,   "
    End If

    xSql = xSql & "       値引区分ﾏｽﾀ取込ﾌﾗｸﾞ         = TBL_COPY.値引区分ﾏｽﾀ取込ﾌﾗｸﾞ    "
    xSql = xSql & "     , 売上区分ﾏｽﾀ取込ﾌﾗｸﾞ         = TBL_COPY.売上区分ﾏｽﾀ取込ﾌﾗｸﾞ    "
    xSql = xSql & "     , ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ             = TBL_COPY.ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ        "
    xSql = xSql & "     , ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ         = TBL_COPY.ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ    "
    xSql = xSql & "     , 客層ﾏｽﾀ取込ﾌﾗｸﾞ             = TBL_COPY.客層ﾏｽﾀ取込ﾌﾗｸﾞ        "
    xSql = xSql & "     , ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ       = TBL_COPY.ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ  "
    xSql = xSql & "     , ﾒﾆｭｰ別税ﾌﾗｸﾞ                = TBL_COPY.ﾒﾆｭｰ別税ﾌﾗｸﾞ           "
    xSql = xSql & "     , ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ          = TBL_COPY.ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ     "
    xSql = xSql & "     , 時間別税抜ﾌﾗｸﾞ              = TBL_COPY.時間別税抜ﾌﾗｸﾞ         "
    xSql = xSql & "     , 時間別単品値引ﾌﾗｸﾞ          = TBL_COPY.時間別単品値引ﾌﾗｸﾞ     "
    xSql = xSql & "     , 時間別席料ﾌﾗｸﾞ              = TBL_COPY.時間別席料ﾌﾗｸﾞ         "
    xSql = xSql & "     , 時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ           = TBL_COPY.時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ      "
    xSql = xSql & "     , 時間別値引ﾌﾗｸﾞ              = TBL_COPY.時間別値引ﾌﾗｸﾞ         "
    xSql = xSql & "     , 客層別税ﾌﾗｸﾞ                = TBL_COPY.客層別税ﾌﾗｸﾞ           "
    xSql = xSql & "     , 客層別単品値引ﾌﾗｸﾞ          = TBL_COPY.客層別単品値引ﾌﾗｸﾞ     "
    xSql = xSql & "     , 客層別席料ﾌﾗｸﾞ              = TBL_COPY.客層別席料ﾌﾗｸﾞ         "
    xSql = xSql & "     , 客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ           = TBL_COPY.客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ      "
    xSql = xSql & "     , 客層別値引ﾌﾗｸﾞ              = TBL_COPY.客層別値引ﾌﾗｸﾞ         "
    xSql = xSql & "     , ﾁｹｯﾄ税抜ﾌﾗｸﾞ                = TBL_COPY.ﾁｹｯﾄ税抜ﾌﾗｸﾞ           "
    xSql = xSql & "     , 個別取込ﾌﾗｸﾞ                = TBL_COPY.個別取込ﾌﾗｸﾞ           "
    xSql = xSql & "     , 個別企業受信ﾊﾟｽ             = TBL_COPY.個別企業受信ﾊﾟｽ        "
    xSql = xSql & "     , ﾃﾝﾎﾟｽﾌﾗｸﾞ                   = TBL_COPY.ﾃﾝﾎﾟｽﾌﾗｸﾞ              "
    xSql = xSql & "     , NECACT部門使用区分          = TBL_COPY.NECACT部門使用区分     "
    xSql = xSql & "     , 時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ          = TBL_COPY.時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ     "
    xSql = xSql & "     , INOUT取込ﾌﾗｸﾞ               = TBL_COPY.INOUT取込ﾌﾗｸﾞ          "
    xSql = xSql & "     , ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD              = TBL_COPY.ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD         "
    xSql = xSql & "     , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD          = TBL_COPY.ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD     "
    xSql = xSql & "     , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称        = TBL_COPY.ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称   "
    xSql = xSql & "     , 営業日合算ﾌﾗｸﾞ              = TBL_COPY.営業日合算ﾌﾗｸﾞ         "
    xSql = xSql & "     , 店舗ﾒﾆｭｰ取込方法            = TBL_COPY.店舗ﾒﾆｭｰ取込方法       "
    xSql = xSql & "     , 個別結果送信ﾒｰﾙｱﾄﾞﾚｽ        = TBL_COPY.個別結果送信ﾒｰﾙｱﾄﾞﾚｽ   "
    xSql = xSql & "     , 上書ﾌﾗｸﾞ                    = TBL_COPY.上書ﾌﾗｸﾞ               "
    xSql = xSql & "     , ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ             = TBL_COPY.ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ        "
    xSql = xSql & "     , NEC合計値引401取込ﾌﾗｸﾞ      = TBL_COPY.NEC合計値引401取込ﾌﾗｸﾞ "
    xSql = xSql & "     , 時間別取込ﾌﾗｸﾞ              = TBL_COPY.時間別取込ﾌﾗｸﾞ         "
    xSql = xSql & "     , ﾒﾆｭｰ別取込ﾌﾗｸﾞ              = TBL_COPY.ﾒﾆｭｰ別取込ﾌﾗｸﾞ         "
    xSql = xSql & "     , 客層別取込ﾌﾗｸﾞ              = TBL_COPY.客層別取込ﾌﾗｸﾞ         "
    xSql = xSql & "     , 券売機設置台数              = TBL_COPY.券売機設置台数         "
    xSql = xSql & "     , 営業開始時刻                = TBL_COPY.営業開始時刻           "
    xSql = xSql & "     , 営業時刻区分                = TBL_COPY.営業時刻区分           "
    xSql = xSql & "     , ﾒﾆｭｰCD取得元区分            = TBL_COPY.ﾒﾆｭｰCD取得元区分       "
    xSql = xSql & "     , ｻｰﾊﾞ優先ﾌﾗｸﾞ                = TBL_COPY.ｻｰﾊﾞ優先ﾌﾗｸﾞ           "
    xSql = xSql & "     , 時間別客層取込ﾌﾗｸﾞ          = TBL_COPY.時間別客層取込ﾌﾗｸﾞ     "
    xSql = xSql & "     , 支払明細取込ﾌﾗｸﾞ            = TBL_COPY.支払明細取込ﾌﾗｸﾞ       "
    xSql = xSql & "     , 値引明細取込ﾌﾗｸﾞ            = TBL_COPY.値引明細取込ﾌﾗｸﾞ       "
    xSql = xSql & "     , ﾁｹｯﾄ売上取込ﾌﾗｸﾞ            = TBL_COPY.ﾁｹｯﾄ売上取込ﾌﾗｸﾞ       "
    xSql = xSql & "     , ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ          = TBL_COPY.ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ     "
    xSql = xSql & "     , 取消明細取込ﾌﾗｸﾞ            = TBL_COPY.取消明細取込ﾌﾗｸﾞ       "
    xSql = xSql & "     , 売上速報取込ﾌﾗｸﾞ            = TBL_COPY.売上速報取込ﾌﾗｸﾞ       "
    xSql = xSql & "     , TECﾌﾘｰ1集計区分             = TBL_COPY.TECﾌﾘｰ1集計区分        "
    xSql = xSql & "     , TECﾌﾘｰ2集計区分             = TBL_COPY.TECﾌﾘｰ2集計区分        "
    xSql = xSql & "     , TECﾌﾘｰ3集計区分             = TBL_COPY.TECﾌﾘｰ3集計区分        "
    xSql = xSql & "     , TECﾒﾆｭｰ別ﾌﾘｰ集計区分        = TBL_COPY.TECﾒﾆｭｰ別ﾌﾘｰ集計区分   "
    xSql = xSql & "     , TEC売上税抜計算             = TBL_COPY.TEC売上税抜計算        "
    xSql = xSql & "     , TEC売上税抜計算端数処理区分 = TBL_COPY.TEC売上税抜計算端数処理区分        "
    xSql = xSql & "     , poscube軽減税率対応ﾌﾗｸﾞ     = TBL_COPY.poscube軽減税率対応ﾌﾗｸﾞ        "
    xSql = xSql & "     , 項目説明                    = TBL_COPY.項目説明               "
    xSql = xSql & "     , 売上日判断基準日時          = TBL_COPY.売上日判断基準日時 "
    xSql = xSql & "     , 売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ         = TBL_COPY.売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ " 
    xSql = xSql & "     , ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ       = TBL_COPY.ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "     , 日報単品値割引ﾌﾗｸﾞ         = TBL_COPY.日報単品値割引ﾌﾗｸﾞ " 
    xSql = xSql & " FROM WM_売上ﾃﾞｰﾀ取込管理 TBL_対象 "
    xSql = xSql & "  INNER JOIN ("
    xSql = xSql & "    SELECT [SessionID] "
    xSql = xSql & "          ,[作成日時] "
    xSql = xSql & "          ,[サーバー名] "
    xSql = xSql & "          ,[企業CD] "
    xSql = xSql & "          ,[店舗CD] "
    xSql = xSql & "          ,[POS種別] "
    xSql = xSql & "          ,[端末番号] "
    xSql = xSql & "          ,[POS企業CD] "
    xSql = xSql & "          ,[値引区分ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[売上区分ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[客層ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[ﾒﾆｭｰ別税ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[時間別税抜ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[時間別単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[時間別席料ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[時間別値引ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[客層別税ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[客層別単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[客層別席料ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[客層別値引ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[ﾁｹｯﾄ税抜ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[個別取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[個別企業受信ﾊﾟｽ] "
    xSql = xSql & "          ,[ﾃﾝﾎﾟｽﾌﾗｸﾞ] "
    xSql = xSql & "          ,[NECACT部門使用区分] "
    xSql = xSql & "          ,[時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[INOUT取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD] "
    xSql = xSql & "          ,[ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD] "
    xSql = xSql & "          ,[ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称] "
    xSql = xSql & "          ,[営業日合算ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[店舗ﾒﾆｭｰ取込方法] "
    xSql = xSql & "          ,[個別結果送信ﾒｰﾙｱﾄﾞﾚｽ] "
    xSql = xSql & "          ,[上書ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[NEC合計値引401取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[時間別取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[ﾒﾆｭｰ別取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[客層別取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[券売機設置台数] "
    xSql = xSql & "          ,[営業開始時刻] "
    xSql = xSql & "          ,[営業時刻区分] "
    xSql = xSql & "          ,[ﾒﾆｭｰCD取得元区分] "
    xSql = xSql & "          ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[時間別客層取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[支払明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[値引明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[ﾁｹｯﾄ売上取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[取消明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[売上速報取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[TECﾌﾘｰ1集計区分] "
    xSql = xSql & "          ,[TECﾌﾘｰ2集計区分] "
    xSql = xSql & "          ,[TECﾌﾘｰ3集計区分] "
    xSql = xSql & "          ,[TECﾒﾆｭｰ別ﾌﾘｰ集計区分] "
    xSql = xSql & "          ,[TEC売上税抜計算] "
    xSql = xSql & "          ,[TEC売上税抜計算端数処理区分] "
    xSql = xSql & "          ,[poscube軽減税率対応ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[項目説明] "
    xSql = xSql & "          ,[売上日判断基準日時] "
    xSql = xSql & "          ,[売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "    FROM [WM_売上ﾃﾞｰﾀ取込管理] WITH(NOLOCK) "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      SessionID = ? "
    xSql = xSql & "      AND 作成日時 = ? "
    xSql = xSql & "      AND サーバー名 = ? "
    xSql = xSql & "      AND 企業CD = ? "
    xSql = xSql & "      AND 店舗CD = ? "
    xSql = xSql & "      AND POS種別 = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)              'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCdCopyWith, 8, 0)      '企業CD（コピー元）, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCdCopyWith, 4, 0)      '店舗CD（コピー元）, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosTypeCopyWith, 2, 0)      'POS種別（コピー元）, numeric(2, 0)
    xSql = xSql & "    ) AS TBL_COPY "
    xSql = xSql & "  ON  TBL_対象.SessionID = TBL_COPY.SessionID "
    xSql = xSql & "  AND TBL_対象.作成日時  = TBL_COPY.作成日時 "
    xSql = xSql & "  AND TBL_対象.サーバー名 = TBL_COPY.サーバー名 "
    xSql = xSql & "  AND TBL_対象.POS種別   = TBL_COPY.POS種別 "
    xSql = xSql & "WHERE  "
    xSql = xSql & "  TBL_対象.SessionID = ? "
    xSql = xSql & "  AND TBL_対象.作成日時 = ? "
    xSql = xSql & "  AND TBL_対象.サーバー名 = ? "
    xSql = xSql & "  AND TBL_対象.企業CD = ? "
    xSql = xSql & "  AND TBL_対象.店舗CD = ? "
    xSql = xSql & "  AND TBL_対象.POS種別 = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)              'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)              '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)              'POS種別, numeric(2, 0)    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkKanri_CopyWith(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWorkKanri_CopyWith = True
    Case Else
        'SQL_NG
        afUpdateWorkKanri_CopyWith = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afUpdateWorkFuka_CopyWith()
'************************************************************************
'*  関数名      : afUpdateWorkFuka_CopyWith
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afUpdateWorkFuka_CopyWith = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "UPDATE WM_売上ﾃﾞｰﾀ取込管理_付加情報 SET "
    xSql = xSql & "       [経路CD]   = TBL_COPY.経路CD "
    xSql = xSql & "      ,[ﾛｸﾞｲﾝID]  = ISNULL(TBL_COPY.接続ﾕｰｻﾞID, '')  "
    xSql = xSql & "      ,[ﾊﾟｽﾜｰﾄﾞ]  = ISNULL(TBL_COPY.接続ﾊﾟｽﾜｰﾄﾞ, '') "
    xSql = xSql & "      ,[ﾌｫﾙﾀﾞﾊﾟｽ] = ISNULL(TBL_COPY.対象ｻｰﾊﾞﾌｫﾙﾀﾞ, '') "
    xSql = xSql & "      ,[速報ﾃﾞｰﾀ受信ﾊﾟｽ]   = TBL_COPY.速報ﾃﾞｰﾀ受信ﾊﾟｽ "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系]   = TBL_COPY.ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系 "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称]   = TBL_COPY.ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称 "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価]   = TBL_COPY.ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価 "
    xSql = xSql & "      ,[税種類設定ﾌﾗｸﾞ]   = TBL_COPY.税種類設定ﾌﾗｸﾞ "
    xSql = xSql & "      ,[新税種類開始日]   = TBL_COPY.新税種類開始日 "
    xSql = xSql & " FROM WM_売上ﾃﾞｰﾀ取込管理_付加情報 TBL_対象 "
    xSql = xSql & "  INNER JOIN ("
    xSql = xSql & "    SELECT [SessionID] "
    xSql = xSql & "          ,[作成日時] "
    xSql = xSql & "          ,[サーバー名] "
    xSql = xSql & "          ,[企業CD] "
    xSql = xSql & "          ,[店舗CD] "
    xSql = xSql & "          ,[POS種別] "
    xSql = xSql & "          ,[ﾒｰｶｰCD] "
    xSql = xSql & "          ,[POS機種名] "
    xSql = xSql & "          ,TBL_付加.[経路CD] "
    xSql = xSql & "          ,TBL_経路.[接続ﾕｰｻﾞID] "
    xSql = xSql & "          ,TBL_経路.[接続ﾊﾟｽﾜｰﾄﾞ] "
    xSql = xSql & "          ,TBL_経路.[対象ｻｰﾊﾞﾌｫﾙﾀﾞ] "
    xSql = xSql & "          ,[店舗説明] "
    xSql = xSql & "          ,[集信終了日] "
    xSql = xSql & "          ,[速報ﾃﾞｰﾀ受信ﾊﾟｽ] "
    xSql = xSql & "          ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系] "
    xSql = xSql & "          ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称] "
    xSql = xSql & "          ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価] "
    xSql = xSql & "          ,[税種類設定ﾌﾗｸﾞ] "
    xSql = xSql & "          ,[新税種類開始日] "
    xSql = xSql & "    FROM [WM_売上ﾃﾞｰﾀ取込管理_付加情報] TBL_付加 WITH(NOLOCK) "
    xSql = xSql & "      LEFT JOIN [MNT_売上ﾃﾞｰﾀ取込集信経路] TBL_経路 WITH(NOLOCK) "
    xSql = xSql & "        ON TBL_付加.経路CD = TBL_経路.経路CD "
    xSql = xSql & "    WHERE "
    xSql = xSql & "      SessionID = ? "
    xSql = xSql & "      AND 作成日時 = ? "
    xSql = xSql & "      AND サーバー名 = ? "
    xSql = xSql & "      AND 企業CD = ? "
    xSql = xSql & "      AND 店舗CD = ? "
    xSql = xSql & "      AND POS種別 = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)              'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCdCopyWith, 8, 0)      '企業CD（コピー元）, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCdCopyWith, 4, 0)      '店舗CD（コピー元）, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosTypeCopyWith, 2, 0)      'POS種別（コピー元）, numeric(2, 0)
    xSql = xSql & "    ) AS TBL_COPY "
    xSql = xSql & "  ON  TBL_対象.SessionID = TBL_COPY.SessionID "
    xSql = xSql & "  AND TBL_対象.作成日時  = TBL_COPY.作成日時 "
    xSql = xSql & "  AND TBL_対象.サーバー名 = TBL_COPY.サーバー名 "
    xSql = xSql & "  AND TBL_対象.POS種別   = TBL_COPY.POS種別 "
    xSql = xSql & "WHERE  "
    xSql = xSql & "  TBL_対象.SessionID = ? "
    xSql = xSql & "  AND TBL_対象.作成日時 = ? "
    xSql = xSql & "  AND TBL_対象.サーバー名 = ? "
    xSql = xSql & "  AND TBL_対象.企業CD = ? "
    xSql = xSql & "  AND TBL_対象.店舗CD = ? "
    xSql = xSql & "  AND TBL_対象.POS種別 = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)              'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)         '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)             'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)              '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)              '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)              'POS種別, numeric(2, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkFuka_CopyWith(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWorkFuka_CopyWith = True
    Case Else
        'SQL_NG
        afUpdateWorkFuka_CopyWith = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Sub asSetWorkKanriJounalize()
'************************************************************************
'*  関数名      : asSetWorkKanriJounalize
'*  機能概要    : ワークテーブル更新用処理（親処理：振り分け）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Call asSetWorkKanriAndFuka_Base()
    Select Case aplngSourceGamenNo
        Case P_CON_GAMEN_NO_1:     '呼び元画面番号１：新規
            Call asSetWorkKanriAndFuka_New()
        Case P_CON_GAMEN_NO_2:     '呼び元画面番号２：コピー元選択
            'Call asSetWorkKanriAndFuka_CopyWith()
        Case P_CON_GAMEN_NO_3:     '呼び元画面番号３：経路
            Call asSetWorkKanriAndFuka_Route()
        Case P_CON_GAMEN_NO_4:     '呼び元画面番号４：売上実績
            Call asSetWorkKanriAndFuka_UriageJisseki()
        Case P_CON_GAMEN_NO_5:     '呼び元画面番号５：マスタ
            Call asSetWorkKanriAndFuka_Master()
        Case P_CON_GAMEN_NO_6:     '呼び元画面番号６：詳細
            Call asSetWorkKanriAndFuka_Detail()
        Case P_CON_GAMEN_NO_7:     '呼び元画面番号７：売上区分
            Call asSetWorkUriageKubun()
        Case P_CON_GAMEN_NO_8:     '呼び元画面番号８：値引区分
            Call asSetWorkNebikiKubun()
        Case P_CON_GAMEN_NO_9:     '呼び元画面番号９：税種類
            Call asSetWorkTaxType()
    End Select
End Sub

Sub asSetWorkKanriAndFuka_Base()
'************************************************************************
'*  関数名      : asSetWorkKanriAndFuka_Base
'*  機能概要    : ワークテーブル更新用処理（基本情報）
'*  引数        : 無し
'*  備考        : 【修正POINT：実績項目追加】
'*                【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'*              : Rev 17.6.26  No.16_077 売上取込エラー改善（POSCUBE) by 吉村み
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    '基本の値をSELECT結果から更新用配列にセット
    apstrSetKanri(P_CON_IDX_WORKKANRI_SESSIONID                     ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_SESSIONID                     , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_SERVERNAME                    ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_SERVERNAME                    , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_CREATEDATE                    ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_CREATEDATE                    , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_KIGYOCD                       ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_KIGYOCD                       , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TENPOCD                       ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TENPOCD                       , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_POSTYPE                       ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_POSTYPE                       , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TANMATSU_NO                   ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TANMATSU_NO                   , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_POSKIGYOCD                    ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_POSKIGYOCD                    , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_NEBIKIMASTER_RCV              ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_NEBIKIMASTER_RCV              , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_URIAGEMASTER_RCV              ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_URIAGEMASTER_RCV              , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_MENUMASTER_RCV                ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_MENUMASTER_RCV                , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_MENUBUMONMASTER_RCV           ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_MENUBUMONMASTER_RCV           , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKUSOMASTER_RCV             ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_KYAKUSOMASTER_RCV             , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_CREDITMASTER_RCV              ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_CREDITMASTER_RCV              , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_MENU_TAX                      ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_MENU_TAX                      , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_MENU_DISCOUNTSEPARATE         ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_MENU_DISCOUNTSEPARATE         , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TIME_TAX                      ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TIME_TAX                      , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TIME_DISCOUNTSEPARATE         ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TIME_DISCOUNTSEPARATE         , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TIME_SEATCHARGE               ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TIME_SEATCHARGE               , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TIME_SERVICE                  ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TIME_SERVICE                  , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TIME_DISCOUNTPAY              ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TIME_DISCOUNTPAY              , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKU_TAX                     ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_KYAKU_TAX                     , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKU_DISCOUNTSEPARATE        ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_KYAKU_DISCOUNTSEPARATE        , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKU_SEATCHARGE              ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_KYAKU_SEATCHARGE              , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKU_SERVICE                 ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_KYAKU_SERVICE                 , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKU_DISCOUNTPAY             ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_KYAKU_DISCOUNTPAY             , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TICKETTAX                     ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TICKETTAX                     , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_KOBETSUTORIKOMI               ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_KOBETSUTORIKOMI               , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_KOBETSUKIGYOPATH              ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_KOBETSUKIGYOPATH              , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TENPOS                        ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TENPOS                        , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_NECACTUSE                     ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_NECACTUSE                     , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_JIKANMENUJISSEKI_RCV          ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_JIKANMENUJISSEKI_RCV          , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_INOUT_RCV                     ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_INOUT_RCV                     , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TAKEOUT_MENUCD                ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TAKEOUT_MENUCD                , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TAKEOUT_REPLACECD             ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TAKEOUT_REPLACECD             , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TAKEOUT_MENUNAME              ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TAKEOUT_MENUNAME              , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_EIGYOBI_GASSAN                ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_EIGYOBI_GASSAN                , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_WAYOF_MENURCV                 ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_WAYOF_MENURCV                 , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_KOBETSUMAILADDRESS            ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_KOBETSUMAILADDRESS            , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_OVERWRITE                     ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_OVERWRITE                     , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_MENUMASTER_DIFF               ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_MENUMASTER_DIFF               , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_NEC401DISCOUNT                ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_NEC401DISCOUNT                , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_JIKAN_RCV                     ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_JIKAN_RCV                     , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_MENUBETSU_RCV                 ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_MENUBETSU_RCV                 , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKUSOJISSEKI_RCV            ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_KYAKUSOJISSEKI_RCV            , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TICKETMACHINE_COUNT           ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TICKETMACHINE_COUNT           , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_OPENTIME                      ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_OPENTIME                      , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_OPENTIME_KUBUN                ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_OPENTIME_KUBUN                , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_MENUCD_SHUTOKUMOTO_KUBUN      ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_MENUCD_SHUTOKUMOTO_KUBUN      , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_SERVERPRIORITY                ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_SERVERPRIORITY                , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_JIKAN_KYAKUSO                 ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_JIKAN_KYAKUSO                 , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_MEISAI_PAY                    ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_MEISAI_PAY                    , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_MEISAI_DISCOUNT               ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_MEISAI_DISCOUNT               , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TICKETURIAGE                  ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TICKETURIAGE                  , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_CREDITURIAGE                  ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_CREDITURIAGE                  , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TORIKESHI                     ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TORIKESHI                     , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_SOKUHOU                       ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_SOKUHOU                       , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TECFREE1SHUKEIKUBUN           ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TECFREE1SHUKEIKUBUN           , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TECFREE2SHUKEIKUBUN           ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TECFREE2SHUKEIKUBUN           , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TECFREE3SHUKEIKUBUN           ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TECFREE3SHUKEIKUBUN           , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TECMENUFREESHUKEIKUBUN        ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TECMENUFREESHUKEIKUBUN        , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TEC_URIAGE_TAX_CALC           ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TEC_URIAGE_TAX_CALC           , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TEC_URIAGE_TAX_CALC_HASU_KUBUN) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TEC_URIAGE_TAX_CALC_HASU_KUBUN, 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_POSCUBE_REDUCED_TAX_RATE_FLAG ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_POSCUBE_REDUCED_TAX_RATE_FLAG , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_EXPLANATION                   ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_EXPLANATION                   , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TAX_HASUSYORI                 ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TAX_HASUSYORI                 , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_MASTER_DATA_RENKEIZUMI        ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_MASTER_DATA_RENKEIZUMI        , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_URIAGE_BASE_DATETIME          ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_URIAGE_BASE_DATETIME          , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_URIAGETICKETMASTER_RCV        ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_URIAGETICKETMASTER_RCV        , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_MENUGROUPMASTER_RCV           ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_MENUGROUPMASTER_RCV           , 0)
    apstrSetKanri(P_CON_IDX_WORKKANRI_TANPIN_DISCOUNT_FLAG          ) = apWorkKanri.RecordTbl(P_CON_IDX_WORKKANRI_TANPIN_DISCOUNT_FLAG          , 0)
      
    apstrSetFuka(P_CON_IDX_WORKFUKA_SESSIONID              ) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_SESSIONID               , 0)
    apstrSetFuka(P_CON_IDX_WORKFUKA_SERVERNAME             ) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_SERVERNAME              , 0)
    apstrSetFuka(P_CON_IDX_WORKFUKA_CREATEDATE             ) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_CREATEDATE              , 0)
    apstrSetFuka(P_CON_IDX_WORKFUKA_KIGYOCD                ) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_KIGYOCD                 , 0)
    apstrSetFuka(P_CON_IDX_WORKFUKA_TENPOCD                ) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_TENPOCD                 , 0)
    apstrSetFuka(P_CON_IDX_WORKFUKA_POSTYPE                ) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_POSTYPE                 , 0)
    apstrSetFuka(P_CON_IDX_WORKFUKA_MAKERCD                ) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_MAKERCD                 , 0)
    apstrSetFuka(P_CON_IDX_WORKFUKA_POSNAME                ) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_POSNAME                 , 0)
    apstrSetFuka(P_CON_IDX_WORKFUKA_KEIROCD                ) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_KEIROCD                 , 0)
    apstrSetFuka(P_CON_IDX_WORKFUKA_LOGINID                ) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_LOGINID                 , 0)
    apstrSetFuka(P_CON_IDX_WORKFUKA_PASSWORD               ) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_PASSWORD                , 0)
    apstrSetFuka(P_CON_IDX_WORKFUKA_FOLDERPATH             ) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_FOLDERPATH              , 0)
    apstrSetFuka(P_CON_IDX_WORKFUKA_TENPO_EXPLANATION      ) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_TENPO_EXPLANATION       , 0)
    apstrSetFuka(P_CON_IDX_WORKFUKA_SHUSHINENDDAY          ) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_SHUSHINENDDAY           , 0)
    apstrSetFuka(P_CON_IDX_WORKFUKA_SOKUHOUDATAPATH        ) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_SOKUHOUDATAPATH         , 0)
    apstrSetFuka(P_CON_IDX_WORKFUKA_SERVERPRIORITY_TAIKEI  ) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_SERVERPRIORITY_TAIKEI   , 0)
    apstrSetFuka(P_CON_IDX_WORKFUKA_SERVERPRIORITY_MEISHO  ) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_SERVERPRIORITY_MEISHO   , 0)
    apstrSetFuka(P_CON_IDX_WORKFUKA_SERVERPRIORITY_GENKA   ) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_SERVERPRIORITY_GENKA    , 0)
    apstrSetFuka(P_CON_IDX_WORKFUKA_TAX_TYPE_SET_FLAG      ) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_TAX_TYPE_SET_FLAG       , 0)
    apstrSetFuka(P_CON_IDX_WORKFUKA_NEW_TAX_TYPE_START_DATE) = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_NEW_TAX_TYPE_START_DATE , 0)

End Sub

Sub asSetWorkKanriAndFuka_New()
'************************************************************************
'*  関数名      : asSetWorkKanriAndFuka_New
'*  機能概要    : ワークテーブル更新用処理（新規画面）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    '必要データ取得

    '店舗CDの変換はナシ
    Dim xlngKigyoCd
    Dim xlngTenpoCd
    xlngKigyoCd = apRequestDataMap.GetStrNullToDefault("idUsableKigyoNew", cStr(aplngKigyoCd))
    xlngTenpoCd = apRequestDataMap.GetStrNullToDefault("idUsableTenpoNew", cStr(aplngTenpoCd))

    '売上ﾃﾞｰﾀ取込管理用
    apstrSetKanri(P_CON_IDX_WORKKANRI_KIGYOCD) = xlngKigyoCd
    apstrSetKanri(P_CON_IDX_WORKKANRI_TENPOCD) = xlngTenpoCd
    apstrSetKanri(P_CON_IDX_WORKKANRI_POSTYPE) = apRequestDataMap.GetStrNullToDefault("idUsableFormat", cStr(aplngPosType))

    'TECの場合、POS企業CDの初期値を持つ（新規時のみ。更新時は設定済みデータをそのまま使用する）
    If aplngNewOrUpdMode = P_CON_DISPLAY_MODE_NEW Then
    If cLng(apstrSetKanri(P_CON_IDX_WORKKANRI_POSTYPE)) = P_CON_POSTYPE_TEC Then
        apstrSetKanri(P_CON_IDX_WORKKANRI_POSKIGYOCD) = cLng(Right("0000000" + cStr(xlngKigyoCd), 4))     '企業CDの末尾4桁
    End If
    End If


    '売上ﾃﾞｰﾀ取込管理_付加情報用
    apstrSetFuka(P_CON_IDX_WORKFUKA_KIGYOCD          ) = xlngKigyoCd
    apstrSetFuka(P_CON_IDX_WORKFUKA_TENPOCD          ) = xlngTenpoCd
    apstrSetFuka(P_CON_IDX_WORKFUKA_POSTYPE          ) = apRequestDataMap.GetStrNullToDefault("idUsableFormat", cStr(aplngPosType))
    apstrSetFuka(P_CON_IDX_WORKFUKA_MAKERCD          ) = apRequestDataMap.GetStrNullToDefault("idUsableMaker", cStr(aplngMakerCd))
    apstrSetFuka(P_CON_IDX_WORKFUKA_POSNAME          ) = apRequestDataMap.GetStrNullToDefault("idUsablePosName", apstrPosName)
    apstrSetFuka(P_CON_IDX_WORKFUKA_TENPO_EXPLANATION) = apRequestDataMap.GetStrNullToDefault("idTenpoComment", "")

    Dim xstrShushinEndDay
    Dim xlngCheckShushinEndDay
    Dim xlngRadioShushinEndDay
    xstrShushinEndDay      = apRequestDataMap.GetStrNullToDefault("idShushinEndDay", left(cfSetDatetime(), 10))
    xlngCheckShushinEndDay = apRequestDataMap.GetLng("idCheckShushinEndDay", 0)
    xlngRadioShushinEndDay = apRequestDataMap.GetLng("nameRadioShushinEndDay", 0)
    Call csOutputLogDebug("asSetWorkKanriAndFuka_Route(tourokuLoad_meisai.asp)", "xstrShushinEndDay = "      & xstrShushinEndDay     , agblnDebugMode)
    Call csOutputLogDebug("asSetWorkKanriAndFuka_Route(tourokuLoad_meisai.asp)", "xlngCheckShushinEndDay = " & xlngCheckShushinEndDay, agblnDebugMode)
    Call csOutputLogDebug("asSetWorkKanriAndFuka_Route(tourokuLoad_meisai.asp)", "xlngRadioShushinEndDay = " & xlngRadioShushinEndDay, agblnDebugMode)
    If (xlngCheckShushinEndDay = 0) Then    
        '集信終了日チェックがOFFの場合、集信終了日はセット無し
        apstrSetFuka(P_CON_IDX_WORKFUKA_SHUSHINENDDAY) = ""
    Else
        If (xlngRadioShushinEndDay = 1) Then    
            'ラジオボタンが１（日付指定）の場合は、画面情報より取得
            apstrSetFuka(P_CON_IDX_WORKFUKA_SHUSHINENDDAY) = xstrShushinEndDay
        Else
            'ラジオボタンが０（当日）の場合は、当日
            apstrSetFuka(P_CON_IDX_WORKFUKA_SHUSHINENDDAY) = left(apstrWorkCreateDate, 10)
        End If
    End If

    '画面で使用の情報更新
    aplngKigyoCd = cLng(apstrSetKanri(P_CON_IDX_WORKKANRI_KIGYOCD))
    aplngTenpoCd = cLng(apstrSetKanri(P_CON_IDX_WORKKANRI_TENPOCD))
    aplngMakerCd = cLng(apstrSetFuka(P_CON_IDX_WORKFUKA_MAKERCD))
    apstrPosName = apstrSetFuka(P_CON_IDX_WORKFUKA_POSNAME)

    '実績・マスタの初期値を取得後、ワークテーブルにセット
    aplngPosType = cLng(apstrSetKanri(P_CON_IDX_WORKKANRI_POSTYPE))
    If Not(afGetTorikomiInfoJisseki()) Then
        Exit Sub
    End If
    '各フラグの初期値設定（新規時のみ。更新時は元からあるデータを使う）
    If aplngNewOrUpdMode = P_CON_DISPLAY_MODE_NEW Then
        Call asSetEveryFlagInitialValue()
    End If

    '全店準拠の場合の値コピー処理
    If aplngFollowZenten = 1 Then
        Call asSetCopyFromZenten()
    End If

End Sub


Sub asSetEveryFlagInitialValue()
'************************************************************************
'*  関数名      : asSetEveryFlagInitialValue
'*  機能概要    : 新規作成時の各取込ﾌﾗｸﾞ初期値をワークテーブル更新用変数に反映
'*  引数        : 無し
'*  備考        : 【修正POINT：実績項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    '時間別取込ﾌﾗｸﾞ
    apstrSetKanri(P_CON_IDX_WORKKANRI_JIKAN_RCV             ) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_JIKANBETSU         , 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_JIKANBETSU         , 0)))
    'ﾒﾆｭｰ別取込ﾌﾗｸﾞ
    apstrSetKanri(P_CON_IDX_WORKKANRI_MENUBETSU_RCV         ) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_MENUBETSU          , 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_MENUBETSU          , 0)))
    '時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ
    apstrSetKanri(P_CON_IDX_WORKKANRI_JIKANMENUJISSEKI_RCV  ) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_JIKANMENUBETSU     , 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_JIKANMENUBETSU     , 0)))
    '客層別取込ﾌﾗｸﾞ
    apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKUSOJISSEKI_RCV    ) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_KYAKUSOBETSU       , 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_KYAKUSOBETSU       , 0)))
    '時間別客層取込ﾌﾗｸﾞ
    apstrSetKanri(P_CON_IDX_WORKKANRI_JIKAN_KYAKUSO         ) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_JIKANKYAKUSOBETSU  , 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_JIKANKYAKUSOBETSU  , 0)))
    '支払明細取込ﾌﾗｸﾞ
    apstrSetKanri(P_CON_IDX_WORKKANRI_MEISAI_PAY            ) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_SHIHARAIMEISAI     , 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_SHIHARAIMEISAI     , 0)))
    '値引明細取込ﾌﾗｸﾞ
    apstrSetKanri(P_CON_IDX_WORKKANRI_MEISAI_DISCOUNT       ) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_NEBIKIMEISAI       , 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_NEBIKIMEISAI       , 0)))
    'ﾁｹｯﾄ売上取込ﾌﾗｸﾞ
    apstrSetKanri(P_CON_IDX_WORKKANRI_TICKETURIAGE          ) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_TICKETURIAGE       , 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_TICKETURIAGE       , 0)))
    'ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ
    apstrSetKanri(P_CON_IDX_WORKKANRI_CREDITURIAGE          ) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_CREDITURIAGE       , 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_CREDITURIAGE       , 0)))
    'INOUT取込ﾌﾗｸﾞ
    apstrSetKanri(P_CON_IDX_WORKKANRI_INOUT_RCV             ) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_INOUT              , 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_INOUT              , 0)))
    '取消明細取込ﾌﾗｸﾞ
    apstrSetKanri(P_CON_IDX_WORKKANRI_TORIKESHI             ) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_TORIKESHIMEISAI    , 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_TORIKESHIMEISAI    , 0)))
    '売上速報取込ﾌﾗｸﾞ ※初期値をOFFとする（ワークテーブルの規定値を"0"に設定し、以下処理をコメントとすることでワーク規定値を生かす）
    'apstrSetKanri(P_CON_IDX_WORKKANRI_SOKUHOU               ) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_SOKUHOU            , 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_SOKUHOU            , 0)))

    'ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ
    apstrSetKanri(P_CON_IDX_WORKKANRI_MENUMASTER_RCV        ) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_MASTER_MENU        , 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_MASTER_MENU        , 0)))
    'ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ
    apstrSetKanri(P_CON_IDX_WORKKANRI_MENUBUMONMASTER_RCV   ) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_MASTER_MENUBUMON   , 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_MASTER_MENUBUMON   , 0)))
    '客層ﾏｽﾀ取込ﾌﾗｸﾞ
    apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKUSOMASTER_RCV     ) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_MASTER_KYAKUSO     , 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_MASTER_KYAKUSO     , 0)))
    'ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ
    apstrSetKanri(P_CON_IDX_WORKKANRI_CREDITMASTER_RCV      ) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_MASTER_CREDIT      , 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_MASTER_CREDIT      , 0)))
    '値引区分ﾏｽﾀ取込ﾌﾗｸﾞ
    apstrSetKanri(P_CON_IDX_WORKKANRI_NEBIKIMASTER_RCV      ) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_MASTER_NEBIKI      , 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_MASTER_NEBIKI      , 0)))
    '売上区分ﾏｽﾀ取込ﾌﾗｸﾞ
    apstrSetKanri(P_CON_IDX_WORKKANRI_URIAGEMASTER_RCV      ) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_MASTER_URIAGE      , 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_MASTER_URIAGE      , 0)))
    '売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ
    apstrSetKanri(P_CON_IDX_WORKKANRI_URIAGETICKETMASTER_RCV) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_MASTER_URIAGETICKET, 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_MASTER_URIAGETICKET, 0)))
    'ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ
    apstrSetKanri(P_CON_IDX_WORKKANRI_MENUGROUPMASTER_RCV   ) = cfIIf(cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_MASTER_MENUGROUP   , 0)) = 2, 1, cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_MASTER_MENUGROUP   , 0)))

End Sub

Sub asSetCopyFromZenten()
'************************************************************************
'*  関数名      : asSetCopyFromZenten
'*  機能概要    : 全店準拠時の全店情報取込
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'************************************************************************
    
    Dim xstrFolderPathWork
    If Not afGetCopyFromZentenInformation() Then
        Exit Sub
    End If

    If apZentenKeiro.RecordCnt > 0 Then
        apstrSetFuka(P_CON_IDX_WORKFUKA_KEIROCD   ) = cLng(apZentenKeiro.RecordTbl(P_CON_IDX_ZENTENKEIRO_KEIROCD, 0))
        apstrSetFuka(P_CON_IDX_WORKFUKA_LOGINID   ) = apZentenKeiro.RecordTbl(P_CON_IDX_ZENTENKEIRO_USERID, 0)
        apstrSetFuka(P_CON_IDX_WORKFUKA_PASSWORD  ) = apZentenKeiro.RecordTbl(P_CON_IDX_ZENTENKEIRO_PASSWORD, 0)
        apstrSetFuka(P_CON_IDX_WORKFUKA_SERVERPRIORITY_TAIKEI) = apZentenKeiro.RecordTbl(P_CON_IDX_ZENTENKEIRO_SERVERPRIORITY_TAIKEI, 0)
        apstrSetFuka(P_CON_IDX_WORKFUKA_SERVERPRIORITY_MEISHO) = apZentenKeiro.RecordTbl(P_CON_IDX_ZENTENKEIRO_SERVERPRIORITY_MEISHO, 0)
        apstrSetFuka(P_CON_IDX_WORKFUKA_SERVERPRIORITY_GENKA ) = apZentenKeiro.RecordTbl(P_CON_IDX_ZENTENKEIRO_SERVERPRIORITY_GENKA, 0)

        'パスは必要なら変換
        xstrFolderPathWork = apZentenKeiro.RecordTbl(P_CON_IDX_ZENTENKEIRO_SERVERFOLDER, 0)
        If (xstrFolderPathWork <> "") Then
            xstrFolderPathWork = afReplaceString(xstrFolderPathWork, _     
                                              P_CON_FOLDER_KIGYOCD,  _
                                              cStr(aplngKigyoCd),    _
                                              cLng(apZentenKeiro.RecordTbl(P_CON_IDX_ZENTENKEIRO_FOLDERCHANGEKIGYOCD, 0)), _
                                              8)
            xstrFolderPathWork = afReplaceString(xstrFolderPathWork, _     
                                              P_CON_FOLDER_TENPOCD,  _
                                              cStr(aplngTenpoCd),    _
                                              cLng(apZentenKeiro.RecordTbl(P_CON_IDX_ZENTENKEIRO_FOLDERCHANGETENPOCD, 0)), _
                                              4)
        End If
        apstrSetFuka(P_CON_IDX_WORKFUKA_FOLDERPATH) = xstrFolderPathWork
    End If


End Sub

Function afGetCopyFromZentenInformation() 
'************************************************************************
'*  関数名      : afGetCopyFromZentenInformation
'*  機能概要    : 全店準拠時の全店情報経路情報取得
'*  引数        : 無し
'*  備考        : [M_売上データ取込管理_付加情報]の全店設定を取得
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afGetCopyFromZentenInformation = False
    Set xParameterList = New ParameterList

    xSql = xSql & "SELECT "
    xSql = xSql & "  TBL_経路.経路CD "
    xSql = xSql & "  , TBL_経路.経路名称 "
    xSql = xSql & "  , TBL_経路.接続IDﾊﾟｽ変更可ﾌﾗｸﾞ "
    xSql = xSql & "  , TBL_経路.接続ﾕｰｻﾞID "
    xSql = xSql & "  , TBL_経路.接続ﾊﾟｽﾜｰﾄﾞ "
    xSql = xSql & "  , TBL_経路.対象ｻｰﾊﾞﾌｫﾙﾀﾞ変更可ﾌﾗｸﾞ "
    xSql = xSql & "  , TBL_経路.対象ｻｰﾊﾞﾌｫﾙﾀﾞ "
    xSql = xSql & "  , TBL_経路.ﾌｫﾙﾀﾞ企業CD置換 "
    xSql = xSql & "  , TBL_経路.ﾌｫﾙﾀﾞ店舗CD置換 "
    xSql = xSql & "  , TBL_付加.ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系 "
    xSql = xSql & "  , TBL_付加.ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称 "
    xSql = xSql & "  , TBL_付加.ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価 "
    xSql = xSql & "  , TBL_付加.税種類設定ﾌﾗｸﾞ "
    xSql = xSql & "  , TBL_付加.新税種類開始日 "
    xSql = xSql & "FROM M_売上ﾃﾞｰﾀ取込管理_付加情報 TBL_付加 WITH(NOLOCK) "
    xSql = xSql & "  LEFT JOIN MNT_売上ﾃﾞｰﾀ取込集信経路 TBL_経路 WITH(NOLOCK) "
    xSql = xSql & "  ON TBL_付加.経路CD = TBL_経路.経路CD "
    xSql = xSql & "WHERE "
    xSql = xSql & "  TBL_付加.企業CD = ? "
    xSql = xSql & "  AND TBL_付加.店舗CD = 0 "
    xSql = xSql & "  AND TBL_付加.POS種別 = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD,  numeric(8, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)

    Set apZentenKeiro = cfSelectArrayData(xSql, xParameterList, "afGetCopyFromZentenInformation(tourokuLoad_meisai.asp)")

    Select Case apZentenKeiro.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apZentenKeiro.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afGetCopyFromZentenInformation = True
End Function


Sub asSetWorkKanriAndFuka_CopyWith()
'************************************************************************
'*  関数名      : asSetWorkKanriAndFuka_CopyWith
'*  機能概要    : ワークテーブル更新用処理（コピー元選択）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    Dim xstrServerFolder

    'コピー元付加情報取得
    If Not afGetMasterFukaCopyWith() Then
        Exit Sub
    End If

    If apMasterFukaCopyWith.RecordCnt = 0 Then
        Exit Sub
    End If

    '経路CD設定
    aplngKeiroCd = apMasterFukaCopyWith.RecordTbl(P_CON_IDX_MASTERFUKA_KEIROCD, 0)

    'コピー元経路情報取得
    If Not afGetSelectedKeiro() Then
        Exit Sub
    End If

    
End Sub


Sub asSetWorkKanriAndFuka_Route()
'************************************************************************
'*  関数名      : asSetWorkKanriAndFuka_Route
'*  機能概要    : ワークテーブル更新用処理（経路）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xstrServerFolder

    apstrSetFuka(P_CON_IDX_WORKFUKA_KEIROCD) = apRequestDataMap.GetStrNullToDefault("idUsableKeiro", cStr(aplngKeiroCd))
    aplngKeiroCd = apstrSetFuka(P_CON_IDX_WORKFUKA_KEIROCD)
    Call csOutputLogDebug("asSetWorkKanriAndFuka_Route(tourokuLoad_meisai.asp)", "選択経路CDセット = " & aplngKeiroCd, agblnDebugMode)

    apstrSetFuka(P_CON_IDX_WORKFUKA_LOGINID   ) = apRequestDataMap.GetStrNullToDefault("idLoginID", "")
    apstrSetFuka(P_CON_IDX_WORKFUKA_PASSWORD  ) = apRequestDataMap.GetStrNullToDefault("idPassword", "")
    apstrSetFuka(P_CON_IDX_WORKFUKA_FOLDERPATH) = apRequestDataMap.GetStrNullToDefault("idServerFolder", "")
    Call csOutputLogDebug("asSetWorkKanriAndFuka_Route(tourokuLoad_meisai.asp)", "選択経路詳細情報ログイン = " & apstrSetFuka(P_CON_IDX_WORKFUKA_LOGINID   ), agblnDebugMode)
    Call csOutputLogDebug("asSetWorkKanriAndFuka_Route(tourokuLoad_meisai.asp)", "選択経路詳細情報パス     = " & apstrSetFuka(P_CON_IDX_WORKFUKA_PASSWORD  ), agblnDebugMode)
    Call csOutputLogDebug("asSetWorkKanriAndFuka_Route(tourokuLoad_meisai.asp)", "選択経路詳細情報フォルダ = " & apstrSetFuka(P_CON_IDX_WORKFUKA_FOLDERPATH), agblnDebugMode)
    
End Sub


Sub asSetWorkKanriAndFuka_UriageJisseki()
'************************************************************************
'*  関数名      : asSetWorkKanriAndFuka_UriageJisseki
'*  機能概要    : ワークテーブル更新用処理（売上実績）
'*  引数        : 無し
'*  備考        : 【修正POINT：実績項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'************************************************************************
    Dim xIdx        '画面表示上の「何行目」か
    Dim xRow        'DBに書き込む場合の「何行目」か
    Dim xValue      '更新値
    Dim xJissekiWrite
    xJissekiWrite = apRequestDataMap.GetLng("idJissekiWrite", 0)
    For xIdx = 0 To xJissekiWrite - 1
        xRow   = apRequestDataMap.GetLng("idJissekiNumber_" & xIdx, 0)
        xValue = apRequestDataMap.GetLng("idJisseki_" & xIdx, 0)
        Call csOutputLogDebug("asSetWorkKanriAndFuka_UriageJisseki(tourokuLoad_meisai.asp)", "xRow = " & xRow, agblnDebugMode)
        Call csOutputLogDebug("asSetWorkKanriAndFuka_UriageJisseki(tourokuLoad_meisai.asp)", "xValue = " & xValue, agblnDebugMode)
        Select Case xRow
            Case  0:
                apstrSetKanri(P_CON_IDX_WORKKANRI_JIKAN_RCV) = xValue
            Case  1:
                apstrSetKanri(P_CON_IDX_WORKKANRI_MENUBETSU_RCV) = xValue
            Case  2:
                apstrSetKanri(P_CON_IDX_WORKKANRI_JIKANMENUJISSEKI_RCV) = xValue
            Case  3:
                apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKUSOJISSEKI_RCV) = xValue
            Case  4:
                apstrSetKanri(P_CON_IDX_WORKKANRI_JIKAN_KYAKUSO) = xValue
            Case  5:
                apstrSetKanri(P_CON_IDX_WORKKANRI_MEISAI_PAY) = xValue
            Case  6:
                apstrSetKanri(P_CON_IDX_WORKKANRI_MEISAI_DISCOUNT) = xValue
            Case  7:
                apstrSetKanri(P_CON_IDX_WORKKANRI_TICKETURIAGE) = xValue
            Case  8:
                apstrSetKanri(P_CON_IDX_WORKKANRI_CREDITURIAGE) = xValue
            Case  9:
                apstrSetKanri(P_CON_IDX_WORKKANRI_INOUT_RCV) = xValue
            Case 10:
                apstrSetKanri(P_CON_IDX_WORKKANRI_TORIKESHI) = xValue
            Case 11:
                apstrSetKanri(P_CON_IDX_WORKKANRI_SOKUHOU) = xValue
        End Select
    Next

    '【16_083 TEC固有修正箇所】
    'POSがTECで、ﾒｰｶｰがTECでない場合、客層の項目は使用無しとする
    If aplngPosType = P_CON_POSTYPE_TEC And _
       CLng(apstrSetFuka(P_CON_IDX_WORKFUKA_MAKERCD)) <> P_CON_MAKERCODE_TEC Then
        apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKUSOJISSEKI_RCV) = 0
        apstrSetKanri(P_CON_IDX_WORKKANRI_JIKAN_KYAKUSO)      = 0
    End If

End Sub


Sub asSetWorkKanriAndFuka_Master()
'************************************************************************
'*  関数名      : asSetWorkKanriAndFuka_Master
'*  機能概要    : ワークテーブル更新用処理（マスタ）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdx        '画面表示上の「何行目」か
    Dim xRow        'DBに書き込む場合の「何カラム目」か
    Dim xValue      '更新値
    Dim xMasterWrite
    xMasterWrite = apRequestDataMap.GetLng("idMasterWrite", 0)
    Call csOutputLogDebug("asSetWorkKanriAndFuka_Master(tourokuLoad_meisai.asp)", "xMasterWrite" & xMasterWrite, agblnDebugMode)
    For xIdx = 0 To xMasterWrite - 1
        xRow   = apRequestDataMap.GetLng("idDBRow_" & xIdx, 0)
        xValue = apRequestDataMap.GetLng("idCheckMaster_" & xIdx, 0)
        Call csOutputLogDebug("asSetWorkKanriAndFuka_Master(tourokuLoad_meisai.asp)", "xRow = " & xRow, agblnDebugMode)
        Call csOutputLogDebug("asSetWorkKanriAndFuka_Master(tourokuLoad_meisai.asp)", "xValue = " & xValue, agblnDebugMode)
        Select Case xRow
            Case  0:
                apstrSetKanri(P_CON_IDX_WORKKANRI_MENUMASTER_RCV) = xValue
            Case  1:
                apstrSetKanri(P_CON_IDX_WORKKANRI_MENUBUMONMASTER_RCV) = xValue
            Case  2:
                apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKUSOMASTER_RCV) = xValue
            Case  3:
                apstrSetKanri(P_CON_IDX_WORKKANRI_URIAGEMASTER_RCV) = xValue
            Case  4:
                apstrSetKanri(P_CON_IDX_WORKKANRI_NEBIKIMASTER_RCV) = xValue
            Case  5:
                apstrSetKanri(P_CON_IDX_WORKKANRI_CREDITMASTER_RCV) = xValue
            Case  6:
                apstrSetKanri(P_CON_IDX_WORKKANRI_URIAGETICKETMASTER_RCV) = xValue
            Case  7:
                apstrSetKanri(P_CON_IDX_WORKKANRI_MENUGROUPMASTER_RCV) = xValue
        End Select
    Next
End Sub


Sub asSetWorkKanriAndFuka_Detail()
'************************************************************************
'*  関数名      : asSetWorkKanriAndFuka_Detail
'*  機能概要    : ワークテーブル更新用処理（詳細）
'*  引数        : 無し
'*  備考        :【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    Dim xIdxCU      '共通、個別の判断
    Dim xIdx        '画面表示上の「何行目」か
    Dim xRow        'DBに書き込む場合の「何行目」か
    Dim xValue      '更新値
    Dim xStyle
    Dim xJissekiWrite
    Dim xstrIdName
    Dim xstrTanmatsuNo

    '以下項目は、使用しない場合は設定値を固定とする
    '※企業独自に使用する項目のため、DB設定の初期値は企業に寄せた設定となっている
    'メニューマスタ差分フラグ
    apstrSetKanri(P_CON_IDX_WORKKANRI_MENUMASTER_DIFF) = 0
    'NEC合計値引401差分フラグ
    apstrSetKanri(P_CON_IDX_WORKKANRI_NEC401DISCOUNT) = 0

    For xIdxCU = 0 To 1
        If xIdxCU = 0 Then
            '共通
            xstrIdName = "Common"
        Else
            '固有
            xstrIdName = "Unique"
        End If
        xJissekiWrite = apRequestDataMap.GetLng("id" & xstrIdName & "Row", 0)
        Call csOutputLogDebug("asSetWorkKanriAndFuka_Detail(tourokuLoad_meisai.asp)", "xJissekiWrite = " & xJissekiWrite, agblnDebugMode)

        For xIdx = 0 To xJissekiWrite - 1
            xStyle = apRequestDataMap.GetLng("idDetail" & xstrIdName & "Style_" & xIdx, 0)
            xRow   = apRequestDataMap.GetLng("idDetail" & xstrIdName & "Value_" & xIdx, 0)
            Select Case xStyle
                Case P_CON_DETAIL_TYPE_RADIO:     'ラジオボタン
                    xValue = apRequestDataMap.GetLng("idDetail" & xstrIdName & "_" & xIdx, 0)
                Case P_CON_DETAIL_TYPE_TEXT, P_CON_DETAIL_TYPE_TEXTZENKAKU:     'テキストBOX
                    xValue = apRequestDataMap.GetStrNullToDefault("idDetail" & xstrIdName & "_" & xIdx, "")
                Case P_CON_DETAIL_TYPE_SELECT:     '時間SELECT（hiddenに値を移し替えて使用）
                    xValue = apRequestDataMap.GetStrNullToDefault("idDetail" & xstrIdName & "_" & xIdx, "")
            End Select

            Call csOutputLogDebug("asSetWorkKanriAndFuka_Detail(tourokuLoad_meisai.asp)", "xStyle = " & xStyle, agblnDebugMode)
            Call csOutputLogDebug("asSetWorkKanriAndFuka_Detail(tourokuLoad_meisai.asp)", "xRow   = " & xRow,   agblnDebugMode)
            Call csOutputLogDebug("asSetWorkKanriAndFuka_Detail(tourokuLoad_meisai.asp)", "xValue = " & xValue, agblnDebugMode)
            Select Case xRow    'DB項目順＝MNT_売上ﾃﾞｰﾀ取込_詳細ﾌﾗｸﾞの順番
                Case  P_CON_ARR_IDX_DETAIL_JIKANBETSUZEINUKI:       
                    '時間別税
                    apstrSetKanri(P_CON_IDX_WORKKANRI_TIME_TAX) = xValue
                Case  P_CON_ARR_IDX_DETAIL_JIKANBETSUTANNEBIKI:     
                    '時間別単品値引
                    apstrSetKanri(P_CON_IDX_WORKKANRI_TIME_DISCOUNTSEPARATE) = xValue
                Case  P_CON_ARR_IDX_DETAIL_JIKANBETSUKAINEBIKI:     
                    '時間別値引
                    apstrSetKanri(P_CON_IDX_WORKKANRI_TIME_DISCOUNTPAY) = xValue
                Case  P_CON_ARR_IDX_DETAIL_JIKANBETSUSEKIRYO:       
                    '時間別席料
                    apstrSetKanri(P_CON_IDX_WORKKANRI_TIME_SEATCHARGE) = xValue
                Case  P_CON_ARR_IDX_DETAIL_JIKANBETSUSERVICE:       
                    '時間別サービス料
                    apstrSetKanri(P_CON_IDX_WORKKANRI_TIME_SERVICE) = xValue
                Case  P_CON_ARR_IDX_DETAIL_MENUBETSUZEINUKI:        
                    'メニュー別税
                    apstrSetKanri(P_CON_IDX_WORKKANRI_MENU_TAX) = xValue
                Case  P_CON_ARR_IDX_DETAIL_MENUBESTUTANNEBIKI:      
                    'メニュー別単品値引
                    apstrSetKanri(P_CON_IDX_WORKKANRI_MENU_DISCOUNTSEPARATE) = xValue
                Case  P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUZEINUKI:     
                    '客層別税
                    apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKU_TAX) = xValue
                Case  P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUTANNEBIKI:   
                    '客層別単品値引
                    apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKU_DISCOUNTSEPARATE) = xValue
                Case  P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUKAINEBIKI:   
                    '客層別値引
                    apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKU_DISCOUNTPAY) = xValue
                Case P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUSEKIRYO:      
                    '客層別席料
                    apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKU_SEATCHARGE) = xValue
                Case P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUSERVICE:      
                    '客層別サービス料
                    apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKU_SERVICE) = xValue
                Case P_CON_ARR_IDX_DETAIL_TICKETZEINUKI:            
                    'チケット税
                    apstrSetKanri(P_CON_IDX_WORKKANRI_TICKETTAX) = xValue
                Case P_CON_ARR_IDX_DETAIL_KOBETSUTORIKOMI:          
                    '個別取込フラグ　…画面からはもらわない
                Case P_CON_ARR_IDX_DETAIL_KOBETSUPATH:              
                    '個別企業受信パス…画面からはもらわない
                Case P_CON_ARR_IDX_DETAIL_TENPOSFLAG:               
                    'テンポスフラグ
                    apstrSetKanri(P_CON_IDX_WORKKANRI_TENPOS) = xValue
                Case P_CON_ARR_IDX_DETAIL_NECACTKUBUN:              
                    'NECACT使用区分
                    apstrSetKanri(P_CON_IDX_WORKKANRI_NECACTUSE) = xValue
                Case P_CON_ARR_IDX_DETAIL_TAKEOUTMENUBASECD:        
                    'テイクアウトメニューCD
                    apstrSetKanri(P_CON_IDX_WORKKANRI_TAKEOUT_MENUCD) = xValue
                Case P_CON_ARR_IDX_DETAIL_TAKEOUTMENUSWAPCD:        
                    'テイクアウトメニュー置換CD
                    apstrSetKanri(P_CON_IDX_WORKKANRI_TAKEOUT_REPLACECD) = xValue
                Case P_CON_ARR_IDX_DETAIL_TAKEOUTMENUSWAPNAME:      
                    'テイクアウトメニュー名
                    apstrSetKanri(P_CON_IDX_WORKKANRI_TAKEOUT_MENUNAME) = xValue
                Case P_CON_ARR_IDX_DETAIL_EIGYOBIGASSAN:            
                    '営業日合算
                    apstrSetKanri(P_CON_IDX_WORKKANRI_EIGYOBI_GASSAN) = xValue
                Case P_CON_ARR_IDX_DETAIL_TENPOMENUFETCH:           
                    '店舗メニュー取込方法
                    apstrSetKanri(P_CON_IDX_WORKKANRI_WAYOF_MENURCV) = xValue
                Case P_CON_ARR_IDX_DETAIL_KOBETSUMAILADDRESS:       
                    '個別結果送信メールアドレス
                    apstrSetKanri(P_CON_IDX_WORKKANRI_KOBETSUMAILADDRESS) = xValue
                Case P_CON_ARR_IDX_DETAIL_OVERWRITEFLAG:            
                    '上書フラグ
                    apstrSetKanri(P_CON_IDX_WORKKANRI_OVERWRITE) = xValue
                Case P_CON_ARR_IDX_DETAIL_MENUDIFF:                 
                    'メニューマスタ差分フラグ
                    apstrSetKanri(P_CON_IDX_WORKKANRI_MENUMASTER_DIFF) = xValue
                Case P_CON_ARR_IDX_DETAIL_NEC401NEBIKI:             
                    'NEC合計値引401差分フラグ
                    apstrSetKanri(P_CON_IDX_WORKKANRI_NEC401DISCOUNT) = xValue
                Case P_CON_ARR_IDX_DETAIL_MENUCD_SHUTOKUMOTO_KUBUN: 
                    'ﾒﾆｭｰCD取得元区分
                    apstrSetKanri(P_CON_IDX_WORKKANRI_MENUCD_SHUTOKUMOTO_KUBUN) = xValue
                Case P_CON_ARR_IDX_DETAIL_SERVERPRIORITY:           
                    'ｻｰﾊﾞ優先ﾌﾗｸﾞ
                    apstrSetKanri(P_CON_IDX_WORKKANRI_SERVERPRIORITY) = xValue
                Case P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_TAIKEI:    
                    'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系
                    apstrSetFuka(P_CON_IDX_WORKFUKA_SERVERPRIORITY_TAIKEI) = xValue
                Case P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_MEISHO:    
                    'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称
                    apstrSetFuka(P_CON_IDX_WORKFUKA_SERVERPRIORITY_MEISHO) = xValue
                Case P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_GENKA:     
                    'ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価
                    apstrSetFuka(P_CON_IDX_WORKFUKA_SERVERPRIORITY_GENKA) = xValue
                Case P_CON_ARR_IDX_DETAIL_EIGYOKAISHITIME:          
                    '営業開始時間（HH:SS）
                    apstrSetKanri(P_CON_IDX_WORKKANRI_OPENTIME) = xValue
                Case P_CON_ARR_IDX_DETAIL_EIGYOKAISHIKUBUN:         
                    '営業開始時刻区分
                    apstrSetKanri(P_CON_IDX_WORKKANRI_OPENTIME_KUBUN) = xValue
                Case P_CON_ARR_IDX_DETAIL_SHOHIZEIHASUSHORI:        
                    '消費税端数処理区分（端末番号企業店舗変換より）
                    apstrSetKanri(P_CON_IDX_WORKKANRI_TAX_HASUSYORI) = xValue
                Case P_CON_ARR_IDX_DETAIL_TECFREE1SHUKEIKUBUN:      
                    'TECﾌﾘｰ1集計区分
                    apstrSetKanri(P_CON_IDX_WORKKANRI_TECFREE1SHUKEIKUBUN) = xValue
                Case P_CON_ARR_IDX_DETAIL_TECFREE2SHUKEIKUBUN:      
                    'TECﾌﾘｰ2集計区分
                    apstrSetKanri(P_CON_IDX_WORKKANRI_TECFREE2SHUKEIKUBUN) = xValue
                Case P_CON_ARR_IDX_DETAIL_TECFREE3SHUKEIKUBUN:              
                    'TECﾌﾘｰ3集計区分
                    apstrSetKanri(P_CON_IDX_WORKKANRI_TECFREE3SHUKEIKUBUN) = xValue
                Case P_CON_ARR_IDX_DETAIL_TECMENUFREESHUKEIKUBUN:           
                    'TECﾒﾆｭｰ別ﾌﾘｰ集計区分
                    apstrSetKanri(P_CON_IDX_WORKKANRI_TECMENUFREESHUKEIKUBUN) = xValue
                Case P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC:              
                    'TEC売上税抜計算
                    apstrSetKanri(P_CON_IDX_WORKKANRI_TEC_URIAGE_TAX_CALC) = xValue
                Case P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC_HASU_KUBUN:   
                    'TEC売上税抜計算端数処理区分
                    apstrSetKanri(P_CON_IDX_WORKKANRI_TEC_URIAGE_TAX_CALC_HASU_KUBUN) = xValue
                    If apstrSetKanri(P_CON_IDX_WORKKANRI_TEC_URIAGE_TAX_CALC) = P_CON_TEC_URIAGE_TAX_CALC_NOT_CALC Then
                        'TEC売上税抜計算がレジ情報のまま取込の場合、初期値をセット
                        apstrSetKanri(P_CON_IDX_WORKKANRI_TEC_URIAGE_TAX_CALC_HASU_KUBUN) = P_CON_TEC_URIAGE_TAX_CALC_HASU_KUBUN_ROUND
                    End If
                Case P_CON_ARR_IDX_DETAIL_POSCUBE_REDUCED_TAX_RATE_FLAG:    
                    'poscube軽減税率対応ﾌﾗｸﾞ
                    apstrSetKanri(P_CON_IDX_WORKKANRI_POSCUBE_REDUCED_TAX_RATE_FLAG) = xValue
                Case P_CON_ARR_IDX_DETAIL_URIAGE_BASE_DATETIME:
                    '売上日判断基準日時
                    apstrSetKanri(P_CON_IDX_WORKKANRI_URIAGE_BASE_DATETIME) = xValue
                Case P_CON_ARR_IDX_DETAIL_TANPIN_DISCOUNT_FLAG:
                    '日報単品値割引ﾌﾗｸﾞ
                    apstrSetKanri(P_CON_IDX_WORKKANRI_TANPIN_DISCOUNT_FLAG) = xValue
            End Select
        Next
    Next

    '【16_083,18_034 TEC固有修正箇所】
    'POSがTECで、ﾒｰｶｰがTECでない場合、ﾌﾘｰ集計区分の項目は使用無しとする
    If aplngPosType = P_CON_POSTYPE_TEC And _
       CLng(apstrSetFuka(P_CON_IDX_WORKFUKA_MAKERCD)) <> P_CON_MAKERCODE_TEC Then
        apstrSetKanri(P_CON_IDX_WORKKANRI_TECFREE1SHUKEIKUBUN) = 0
        apstrSetKanri(P_CON_IDX_WORKKANRI_TECFREE2SHUKEIKUBUN) = 0
        apstrSetKanri(P_CON_IDX_WORKKANRI_TECFREE3SHUKEIKUBUN) = 0
        apstrSetKanri(P_CON_IDX_WORKKANRI_TECMENUFREESHUKEIKUBUN) = 0
    End If


    'ループ外の値設定
    Dim xstrLocalFolder
    
    Call csOutputLogDebug("asSetWorkKanriAndFuka_Detail(tourokuLoad_meisai.asp)", "apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_EACH_KIGYOSWAPCD, 0):" & apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_EACH_KIGYOSWAPCD, 0) , agblnDebugMode)
    Call csOutputLogDebug("asSetWorkKanriAndFuka_Detail(tourokuLoad_meisai.asp)", "apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_EACH_TENPOSWAPCD, 0):" & apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_EACH_TENPOSWAPCD, 0) , agblnDebugMode)


    If (apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_EACH_PATH, 0) <> "") Then
        apstrSetKanri(P_CON_IDX_WORKKANRI_KOBETSUTORIKOMI)  = 1  '個別取込あり
        xstrLocalFolder = apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_EACH_PATH, 0)
        xstrLocalFolder = afReplaceString(xstrLocalFolder,      _     
                                          P_CON_FOLDER_KIGYOCD,  _
                                          cStr(aplngKigyoCd),    _
                                          cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_EACH_KIGYOSWAPCD, 0)), _
                                          8)
        xstrLocalFolder = afReplaceString(xstrLocalFolder,      _     
                                          P_CON_FOLDER_TENPOCD,  _
                                          cStr(aplngTenpoCd),    _
                                          cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_EACH_TENPOSWAPCD, 0)), _
                                          4)
        apstrSetKanri(P_CON_IDX_WORKKANRI_KOBETSUKIGYOPATH)  = xstrLocalFolder

    Else
        apstrSetKanri(P_CON_IDX_WORKKANRI_KOBETSUTORIKOMI)   = 0  '個別取込無し
        apstrSetKanri(P_CON_IDX_WORKKANRI_KOBETSUKIGYOPATH)  = ""

    End If
    Call csOutputLogDebug("asSetWorkKanriAndFuka_Detail(tourokuLoad_meisai.asp)", "apstrSetKanri(P_CON_IDX_WORKKANRI_KOBETSUTORIKOMI) :" & apstrSetKanri(P_CON_IDX_WORKKANRI_KOBETSUTORIKOMI) , agblnDebugMode)
    Call csOutputLogDebug("asSetWorkKanriAndFuka_Detail(tourokuLoad_meisai.asp)", "apstrSetKanri(P_CON_IDX_WORKKANRI_KOBETSUKIGYOPATH):" & apstrSetKanri(P_CON_IDX_WORKKANRI_KOBETSUKIGYOPATH), agblnDebugMode)

    Call csOutputLogDebug("asSetWorkKanriAndFuka_Detail(tourokuLoad_meisai.asp)", "apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_SOKUHOU_KIGYOSWAPCD, 0):" & apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_SOKUHOU_KIGYOSWAPCD, 0) , agblnDebugMode)
    Call csOutputLogDebug("asSetWorkKanriAndFuka_Detail(tourokuLoad_meisai.asp)", "apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_SOKUHOU_TENPOSWAPCD, 0):" & apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_SOKUHOU_TENPOSWAPCD, 0) , agblnDebugMode)


    If (apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_SOKUHOU_PATH, 0) <> "" And apstrSetKanri(P_CON_IDX_WORKKANRI_SOKUHOU) = "1") Then
        Call asMakeSokuhouDataPath(xstrLocalFolder,aplngKigyoCd,aplngTenpoCd,apSelectedKeiro)
        apstrSetFuka(P_CON_IDX_WORKFUKA_SOKUHOUDATAPATH)  = xstrLocalFolder

    Else
        apstrSetFuka(P_CON_IDX_WORKFUKA_SOKUHOUDATAPATH)  = ""

    End If
    Call csOutputLogDebug("asSetWorkKanriAndFuka_Detail(tourokuLoad_meisai.asp)", "apstrSetKanri(P_CON_IDX_WORKKANRI_SOKUHOU) :" & apstrSetKanri(P_CON_IDX_WORKKANRI_SOKUHOU) , agblnDebugMode)
    Call csOutputLogDebug("asSetWorkKanriAndFuka_Detail(tourokuLoad_meisai.asp)", "apstrSetFuka(P_CON_IDX_WORKFUKA_SOKUHOUDATAPATH):" & apstrSetFuka(P_CON_IDX_WORKFUKA_SOKUHOUDATAPATH), agblnDebugMode)
    apstrSetKanri(P_CON_IDX_WORKKANRI_POSKIGYOCD) =  apRequestDataMap.GetStrNullToDefault("idPosKigyoCd", "")
    
    xstrTanmatsuNo =apRequestDataMap.GetStrNullToDefault("idPosTanmatsuNo", "")

    apstrSetKanri(P_CON_IDX_WORKKANRI_TANMATSU_NO) = xstrTanmatsuNo
End Sub


Sub asSetWorkUriageKubun()
'************************************************************************
'*  関数名      : asSetWorkUriageKubun
'*  機能概要    : ワークテーブル更新用処理（売上区分）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 19.10.31 No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加 by 吉村み
'************************************************************************
    Dim xstrServerFolder
    Dim xlngRowCount
    Dim xIdx
    Dim xlngInsertCount
    xlngRowCount = apRequestDataMap.GetLng("idUriageRowCount", 0)

    xlngInsertCount = 0
    For xIdx = 0 To xlngRowCount
        Call csOutputLogDebug("asSetWorkUriageKubun(tourokuLoad_meisai.asp)", "apstrSetUriageKubun, xIdx = " & xIdx, agblnDebugMode)
        If apRequestDataMap.GetStrNullToDefault("idNumber_" & xIdx, "") = "" Then
            'Noなしは、該当行スキップ
        Else
            ReDim Preserve apstrSetUriageKubun(8, xlngInsertCount)

            apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_KIGYOCD,       xlngInsertCount) = aplngKigyoCd
            apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_TENPOCD,       xlngInsertCount) = aplngTenpoCd
            apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_URIAGEKUBUNCD, xlngInsertCount) = apRequestDataMap.GetLng("idNumber_" & xIdx, 0)
            apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_URIAGEKUBUN,   xlngInsertCount) = apRequestDataMap.GetLng("idKubun_" & xIdx,  0)
            apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_SHIHARAINAME,  xlngInsertCount) = apRequestDataMap.GetStrNullToDefault("idName_" & xIdx, "")
            If (Not afConversionPosTypeToPosKubun(aplngPosType)) Then
                exit Sub
            End If
            apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_POSKUBUN,      xlngInsertCount) = aplngPosKubun
            apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_TICKETCD,      xlngInsertCount) = apRequestDataMap.GetLng("idTicket_" & xIdx, 0)
            apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_PRIORITY,      xlngInsertCount) = apRequestDataMap.GetLng("idPriority_" & xIdx, 99)    '優先順位のデフォルト値は「99」

            Call csOutputLogDebug("asSetWorkUriageKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_URIAGEKUBUN_KIGYOCD = " &       apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_KIGYOCD      , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkUriageKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_URIAGEKUBUN_TENPOCD = " &       apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_TENPOCD      , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkUriageKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_URIAGEKUBUN_URIAGEKUBUNCD = " & apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_URIAGEKUBUNCD, xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkUriageKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_URIAGEKUBUN_URIAGEKUBUN = " &   apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_URIAGEKUBUN  , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkUriageKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_URIAGEKUBUN_SHIHARAINAME = " &  apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_SHIHARAINAME , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkUriageKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_URIAGEKUBUN_TICKETCD = " &      apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_TICKETCD     , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkUriageKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_URIAGEKUBUN_PRIORITY = " &      apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_PRIORITY     , xlngInsertCount), agblnDebugMode)
            xlngInsertCount = xlngInsertCount + 1
        End If
    Next
    aplngUriageUsed = xlngInsertCount

    If apRequestDataMap.GetLng("idGaibuRenkei", 0) = 2 Then
        Call csOutputLogDebug("asSetWorkUriageKubun(tourokuLoad_meisai.asp)", "外部連携開始" , agblnDebugMode)
        xlngInsertCount = 0
        For xIdx = 0 To xlngRowCount
            If apRequestDataMap.GetStrNullToDefault("idNumber_" & xIdx, "") = "" Or apRequestDataMap.GetLng("idEditable_" & xIdx, 0) = 0 Then
                'Noなし、編集不可は、該当行スキップ
            Else
                ReDim Preserve apstrSetUriageRenkei(5, xlngInsertCount)

                apstrSetUriageRenkei(P_CON_IDX_URIAGERENKEI_KIGYOCD,       xlngInsertCount) = aplngKigyoCd
                apstrSetUriageRenkei(P_CON_IDX_URIAGERENKEI_TENPOCD,       xlngInsertCount) = aplngTenpoCd
                apstrSetUriageRenkei(P_CON_IDX_URIAGERENKEI_URIAGEKUBUNCD, xlngInsertCount) = apRequestDataMap.GetLng("idNumber_" & xIdx, 0)
                apstrSetUriageRenkei(P_CON_IDX_URIAGERENKEI_POSTYPE,       xlngInsertCount) = aplngPosType
                apstrSetUriageRenkei(P_CON_IDX_URIAGERENKEI_GAIBUCD,       xlngInsertCount) = apRequestDataMap.GetStrNullToDefault("idGaibu_" & xIdx, "")

                Call csOutputLogDebug("asSetWorkUriageKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_URIAGERENKEI_KIGYOCD = " &       apstrSetUriageRenkei(P_CON_IDX_URIAGERENKEI_KIGYOCD      , xlngInsertCount), agblnDebugMode)
                Call csOutputLogDebug("asSetWorkUriageKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_URIAGERENKEI_TENPOCD = " &       apstrSetUriageRenkei(P_CON_IDX_URIAGERENKEI_TENPOCD      , xlngInsertCount), agblnDebugMode)
                Call csOutputLogDebug("asSetWorkUriageKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_URIAGERENKEI_URIAGEKUBUNCD = " & apstrSetUriageRenkei(P_CON_IDX_URIAGERENKEI_URIAGEKUBUNCD, xlngInsertCount), agblnDebugMode)
                Call csOutputLogDebug("asSetWorkUriageKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_URIAGERENKEI_POSTYPE = "       & apstrSetUriageRenkei(P_CON_IDX_URIAGERENKEI_POSTYPE      , xlngInsertCount), agblnDebugMode)
                Call csOutputLogDebug("asSetWorkUriageKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_URIAGERENKEI_GAIBUCD = " &       apstrSetUriageRenkei(P_CON_IDX_URIAGERENKEI_GAIBUCD      , xlngInsertCount), agblnDebugMode)
                xlngInsertCount = xlngInsertCount  + 1
            End If
        Next

    End If
    
End Sub


Sub asSetWorkNebikiKubun()
'************************************************************************
'*  関数名      : asSetWorkNebikiKubun
'*  機能概要    : ワークテーブル更新用処理（値引区分）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xstrServerFolder
    Dim xlngRowCount
    Dim xIdx
    Dim xlngInsertCount
    xlngRowCount = apRequestDataMap.GetLng("idNebikiRowCount", 0)

    xlngInsertCount = 0
    For xIdx = 0 To xlngRowCount - 1
        Call csOutputLogDebug("asSetWorkNebikiKubun(tourokuLoad_meisai.asp)", "apstrSetNebikiKubun, xIdx = " & xIdx, agblnDebugMode)
        If apRequestDataMap.GetStrNullToDefault("idNumber_" & xIdx, "") = "" Or apRequestDataMap.GetLng("idEditable_" & xIdx, 0) = 0 Then
            'Noなし、編集不可は、該当行スキップ
        Else
            ReDim Preserve apstrSetNebikiKubun(8, xlngInsertCount)

            apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_KIGYOCD,       xlngInsertCount) = aplngKigyoCd
            apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_TENPOCD,       xlngInsertCount) = aplngTenpoCd
            apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_NEBIKIKUBUNCD, xlngInsertCount) = apRequestDataMap.GetLng("idNumber_" & xIdx, 0)
            apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_NEBIKIKUBUN,   xlngInsertCount) = apRequestDataMap.GetLng("idKubun_" & xIdx,  0)
            apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_NAME,          xlngInsertCount) = apRequestDataMap.GetStrNullToDefault("idName_" & xIdx, "")
            If (Not afConversionPosTypeToPosKubun(aplngPosType)) Then
                exit Sub
            End If
            apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_POSKUBUN,      xlngInsertCount) = aplngPosKubun
            apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_TICKETCD,      xlngInsertCount) = apRequestDataMap.GetLng("idTicket_" & xIdx, 0)
            apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_PRIORITY,      xlngInsertCount) = apRequestDataMap.GetLng("idPriority_" & xIdx, 99)    '優先順位のデフォルト値は「99」

            Call csOutputLogDebug("asSetWorkNebikiKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_NEBIKIKUBUN_KIGYOCD = " &       apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_KIGYOCD      , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkNebikiKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_NEBIKIKUBUN_TENPOCD = " &       apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_TENPOCD      , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkNebikiKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_NEBIKIKUBUN_NEBIKIKUBUNCD = " & apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_NEBIKIKUBUNCD, xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkNebikiKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_NEBIKIKUBUN_NEBIKIKUBUN = " &   apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_NEBIKIKUBUN  , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkNebikiKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_NEBIKIKUBUN_NAME = " &          apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_NAME         , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkNebikiKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_NEBIKIKUBUN_TICKETCD = " &      apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_TICKETCD     , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkNebikiKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_NEBIKIKUBUN_PRIORITY = " &      apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_PRIORITY     , xlngInsertCount), agblnDebugMode)
            xlngInsertCount = xlngInsertCount + 1
        End If
    Next
    aplngNebikiUsed = xlngInsertCount

    If apRequestDataMap.GetLng("idGaibuRenkei", 0) = 2 Then
        Call csOutputLogDebug("asSetWorkNebikiKubun(tourokuLoad_meisai.asp)", "外部連携開始" , agblnDebugMode)
        xlngInsertCount = 0
        For xIdx = 0 To xlngRowCount - 1
            If apRequestDataMap.GetStrNullToDefault("idNumber_" & xIdx, "") = "" Or apRequestDataMap.GetLng("idEditable_" & xIdx, 0) = 0 Then
                'Noなし、編集不可は、該当行スキップ
            Else
                ReDim Preserve apstrSetNebikiRenkei(4, xlngInsertCount)

                apstrSetNebikiRenkei(P_CON_IDX_NEBIKIRENKEI_KIGYOCD,       xlngInsertCount) = aplngKigyoCd
                apstrSetNebikiRenkei(P_CON_IDX_NEBIKIRENKEI_TENPOCD,       xlngInsertCount) = aplngTenpoCd
                apstrSetNebikiRenkei(P_CON_IDX_NEBIKIRENKEI_NEBIKIKUBUNCD, xlngInsertCount) = apRequestDataMap.GetLng("idNumber_" & xIdx, 0)
                apstrSetNebikiRenkei(P_CON_IDX_NEBIKIRENKEI_GAIBUCD,       xlngInsertCount) = apRequestDataMap.GetStrNullToDefault("idGaibu_" & xIdx, "")

                Call csOutputLogDebug("asSetWorkNebikiKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_NEBIKIRENKEI_KIGYOCD = " &       apstrSetNebikiRenkei(P_CON_IDX_NEBIKIRENKEI_KIGYOCD      , xlngInsertCount), agblnDebugMode)
                Call csOutputLogDebug("asSetWorkNebikiKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_NEBIKIRENKEI_TENPOCD = " &       apstrSetNebikiRenkei(P_CON_IDX_NEBIKIRENKEI_TENPOCD      , xlngInsertCount), agblnDebugMode)
                Call csOutputLogDebug("asSetWorkNebikiKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_NEBIKIRENKEI_NEBIKIKUBUNCD = " & apstrSetNebikiRenkei(P_CON_IDX_NEBIKIRENKEI_NEBIKIKUBUNCD, xlngInsertCount), agblnDebugMode)
                Call csOutputLogDebug("asSetWorkNebikiKubun(tourokuLoad_meisai.asp)", "P_CON_IDX_NEBIKIRENKEI_GAIBUCD = " &       apstrSetNebikiRenkei(P_CON_IDX_NEBIKIRENKEI_GAIBUCD      , xlngInsertCount), agblnDebugMode)
                xlngInsertCount = xlngInsertCount  + 1
            End If
        Next

    End If
    
End Sub

Sub asSetWorkTaxType()
'************************************************************************
'*  関数名      : asSetWorkTaxType
'*  機能概要    : ワークテーブル更新用処理（税種類）
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xlngRowCount
    Dim xIdx
    Dim xlngInsertCount
    xlngRowCount = apRequestDataMap.GetLng("idTaxTypeRowCount", 0)

    xlngInsertCount = 0
    If apRequestDataMap.GetLng("nameTaxType", 0) = P_CON_TAX_TYPE_SET Then
        '税種類を設定する
        For xIdx = 0 To xlngRowCount - 1
            Call csOutputLogDebug("asSetWorkTaxType(tourokuLoad_meisai.asp)", "asSetWorkTaxType, xIdx = " & xIdx, agblnDebugMode)
            ReDim Preserve apstrSetTaxType(10, xlngInsertCount)
            apstrSetTaxType(P_CON_IDX_TAX_TYPE_KIGYO_CD               , xlngInsertCount) = aplngKigyoCd
            apstrSetTaxType(P_CON_IDX_TAX_TYPE_TENPO_CD               , xlngInsertCount) = aplngTenpoCd
            apstrSetTaxType(P_CON_IDX_TAX_TYPE_POS_TYPE               , xlngInsertCount) = aplngPosType
            apstrSetTaxType(P_CON_IDX_TAX_TYPE_TAX_TYPE_CD            , xlngInsertCount) = apRequestDataMap.GetLng("idTaxTypeCd_" & xIdx, 0)
            apstrSetTaxType(P_CON_IDX_TAX_TYPE_TAX_TYPE_NAME          , xlngInsertCount) = apRequestDataMap.GetStrNullToDefault("idTaxTypeName_" & xIdx, "")
            apstrSetTaxType(P_CON_IDX_TAX_TYPE_TAX_KUBUN              , xlngInsertCount) = apRequestDataMap.GetLng("nameTaxKubun_" & xIdx, 0)
            apstrSetTaxType(P_CON_IDX_TAX_TYPE_TAX_RATE_KUBUN         , xlngInsertCount) = apRequestDataMap.GetLng("nameTaxRateKubun_" & xIdx, 0)
            apstrSetTaxType(P_CON_IDX_TAX_TYPE_TAX_KUBUN_NEW          , xlngInsertCount) = apRequestDataMap.GetLng("nameTaxKubunNew_" & xIdx, 0)
            apstrSetTaxType(P_CON_IDX_TAX_TYPE_TAX_RATE_KUBUN_NEW     , xlngInsertCount) = apRequestDataMap.GetLng("nameTaxRateKubunNew_" & xIdx, 0)
            apstrSetTaxType(P_CON_IDX_TAX_TYPE_SET_FLAG               , xlngInsertCount) = apRequestDataMap.GetLng("nameTaxType", 0)
            apstrSetTaxType(P_CON_IDX_TAX_TYPE_NEW_TAX_TYPE_START_DATE, xlngInsertCount) = apRequestDataMap.GetStrNullToDefault("idNewTaxTypeStartDay", "9999/99/99")

            Call csOutputLogDebug("asSetWorkTaxType(tourokuLoad_meisai.asp)", "P_CON_IDX_TAX_TYPE_KIGYO_CD = "                & apstrSetTaxType(P_CON_IDX_TAX_TYPE_KIGYO_CD               , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkTaxType(tourokuLoad_meisai.asp)", "P_CON_IDX_TAX_TYPE_TENPO_CD = "                & apstrSetTaxType(P_CON_IDX_TAX_TYPE_TENPO_CD               , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkTaxType(tourokuLoad_meisai.asp)", "P_CON_IDX_TAX_TYPE_POS_TYPE = "                & apstrSetTaxType(P_CON_IDX_TAX_TYPE_POS_TYPE               , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkTaxType(tourokuLoad_meisai.asp)", "P_CON_IDX_TAX_TYPE_TAX_TYPE_CD = "             & apstrSetTaxType(P_CON_IDX_TAX_TYPE_TAX_TYPE_CD            , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkTaxType(tourokuLoad_meisai.asp)", "P_CON_IDX_TAX_TYPE_TAX_TYPE_NAME = "           & apstrSetTaxType(P_CON_IDX_TAX_TYPE_TAX_TYPE_NAME          , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkTaxType(tourokuLoad_meisai.asp)", "P_CON_IDX_TAX_TYPE_TAX_KUBUN = "               & apstrSetTaxType(P_CON_IDX_TAX_TYPE_TAX_KUBUN              , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkTaxType(tourokuLoad_meisai.asp)", "P_CON_IDX_TAX_TYPE_TAX_RATE_KUBUN = "          & apstrSetTaxType(P_CON_IDX_TAX_TYPE_TAX_RATE_KUBUN         , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkTaxType(tourokuLoad_meisai.asp)", "P_CON_IDX_TAX_TYPE_TAX_KUBUN_NEW = "           & apstrSetTaxType(P_CON_IDX_TAX_TYPE_TAX_KUBUN_NEW          , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkTaxType(tourokuLoad_meisai.asp)", "P_CON_IDX_TAX_TYPE_TAX_RATE_KUBUN_NEW = "      & apstrSetTaxType(P_CON_IDX_TAX_TYPE_TAX_RATE_KUBUN_NEW     , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkTaxType(tourokuLoad_meisai.asp)", "P_CON_IDX_TAX_TYPE_SET_FLAG = "                & apstrSetTaxType(P_CON_IDX_TAX_TYPE_SET_FLAG               , xlngInsertCount), agblnDebugMode)
            Call csOutputLogDebug("asSetWorkTaxType(tourokuLoad_meisai.asp)", "P_CON_IDX_TAX_TYPE_NEW_TAX_TYPE_START_DATE = " & apstrSetTaxType(P_CON_IDX_TAX_TYPE_NEW_TAX_TYPE_START_DATE, xlngInsertCount), agblnDebugMode)
            xlngInsertCount = xlngInsertCount + 1
        Next
    Else
        'メーカーの推奨設定を使用する
        ReDim Preserve apstrSetTaxType(10, xlngInsertCount)
        apstrSetTaxType(P_CON_IDX_TAX_TYPE_SET_FLAG               , xlngInsertCount) = apRequestDataMap.GetLng("nameTaxType", 0)
        apstrSetTaxType(P_CON_IDX_TAX_TYPE_NEW_TAX_TYPE_START_DATE, xlngInsertCount) = "9999/99/99"
    End If

End Sub

Function afConversionPosTypeToPosKubun(byVal vlngPosType)
'************************************************************************
'*  関数名      : afConversitonPosTypeToPosKubun
'*  機能概要    : 売上区分、値引区分の「POS区分」を「POS種別」をもとに設定
'*  引数        : POS種別
'*  戻り値      : 取得POS区分
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afConversionPosTypeToPosKubun = False
    Set xParameterList = New ParameterList

    aplngPosKubun = 9       '未使用値を設定

    xSql = xSql & "SELECT [POS区分]  "
    xSql = xSql & "FROM [MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ] WITH (NOLOCK)  "
    xSql = xSql & "WHERE [POS種別] = ?  "
    Call xParameterList.AddNumeric(vlngPosType, 2, 0)      'POS種別, numeric(2, 0)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afConversionPosTypeToPosKubun(tourokuLoad_meisai.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngPosKubun = xDBResult.RecordTbl(0, 0)
    Case Else
        'SQL_DATA_NONE
        'SQL_NG
        If apZentenKeiro.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing

    afConversionPosTypeToPosKubun = True
    
End Function
      

Function afGetMasterFukaCopyWith()
'************************************************************************
'*  関数名      : afGetMasterFukaCopyWith
'*  機能概要    : コピー元の付加情報取得（経路CD取得のため）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetMasterFukaCopyWith = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT  "
    xSql = xSql & "       [企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[POS種別] "
    xSql = xSql & "      ,[ﾒｰｶｰCD] "
    xSql = xSql & "      ,[POS機種名] "
    xSql = xSql & "      ,[経路CD] "
    xSql = xSql & "      ,[ﾛｸﾞｲﾝID] "
    xSql = xSql & "      ,[ﾊﾟｽﾜｰﾄﾞ] "
    xSql = xSql & "      ,[ﾌｫﾙﾀﾞﾊﾟｽ] "
    xSql = xSql & "      ,[店舗説明] "
    xSql = xSql & "      ,[集信終了日] "
    xSql = xSql & "      ,[速報ﾃﾞｰﾀ受信ﾊﾟｽ] "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系] "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称] "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価] "
    xSql = xSql & "      ,[税種類設定ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[新税種類開始日] "
    xSql = xSql & "  FROM [M_売上ﾃﾞｰﾀ取込管理_付加情報] WITH(NOLOCK) "
    xSql = xSql & "  WHERE"
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    xSql = xSql & "   AND [POS種別] = ? "

    Call xParameterList.AddNumeric(aplngKigyoCdCopyWith, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCdCopyWith, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)              'POS種別, numeric(2, 0)
    
    Set apMasterFukaCopyWith = cfSelectArrayData(xSql, xParameterList, "afGetMasterFukaCopyWith(tourokuLoad_meisai.asp)")

    Select Case apMasterFukaCopyWith.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apMasterFukaCopyWith.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetMasterFukaCopyWith = True
    
End Function


Function afDeleteWorkKanri()
'************************************************************************
'*  関数名      : afDeleteWorkKanri
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWorkKanri = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_売上ﾃﾞｰﾀ取込管理] "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [SessionID] = ? "
    xSql = xSql & "   AND [作成日時] = ? "
    xSql = xSql & "   AND [サーバー名] = ? "
    xSql = xSql & "   AND [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    xSql = xSql & "   AND [POS種別] = ? "

    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWorkKanri(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWorkKanri = True
    Case Else
        'SQL_NG
        afDeleteWorkKanri = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afDeleteWorkFuka()
'************************************************************************
'*  関数名      : afDeleteWorkFuka
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWorkFuka = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_売上ﾃﾞｰﾀ取込管理_付加情報] "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [SessionID] = ? "
    xSql = xSql & "   AND [作成日時] = ? "
    xSql = xSql & "   AND [サーバー名] = ? "
    xSql = xSql & "   AND [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    xSql = xSql & "   AND [POS種別] = ? "

    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWorkFuka(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWorkFuka = True
    Case Else
        'SQL_NG
        afDeleteWorkFuka = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afDeleteWorkUriageKubunJounalize()
'************************************************************************
'*  関数名      : afDeleteWorkUriageKubunJounalize
'*  機能概要    : ワークテーブル内のデータ事前削除（売上区分親処理）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    
    afDeleteWorkUriageKubunJounalize = false
    If Not afDeleteWorkUriageKubun() Then
        Exit Function
    End If
    If Not afDeleteWorkUriageKubun2() Then
        Exit Function
    End If
    If Not afDeleteWorkUriageKubunRenkei() Then
        Exit Function
    End If
    afDeleteWorkUriageKubunJounalize = true
End Function


Function afDeleteWorkUriageKubun()
'************************************************************************
'*  関数名      : afDeleteWorkUriageKubun
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWorkUriageKubun = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_売上区分] "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [SessionID] = ? "
    xSql = xSql & "   AND [作成日時] = ? "
    xSql = xSql & "   AND [サーバー名] = ? "
    xSql = xSql & "   AND [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "

    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWorkUriageKubun(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWorkUriageKubun = True
    Case Else
        'SQL_NG
        afDeleteWorkUriageKubun = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afDeleteWorkUriageKubun2()
'************************************************************************
'*  関数名      : afDeleteWorkUriageKubun2
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWorkUriageKubun2 = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_売上区分2] "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [SessionID] = ? "
    xSql = xSql & "   AND [作成日時] = ? "
    xSql = xSql & "   AND [サーバー名] = ? "
    xSql = xSql & "   AND [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "

    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWorkUriageKubun2(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWorkUriageKubun2 = True
    Case Else
        'SQL_NG
        afDeleteWorkUriageKubun2 = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afDeleteWorkUriageKubunRenkei()
'************************************************************************
'*  関数名      : afDeleteWorkUriageKubunRenkei
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWorkUriageKubunRenkei = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_売上区分連携] "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [SessionID] = ? "
    xSql = xSql & "   AND [作成日時] = ? "
    xSql = xSql & "   AND [サーバー名] = ? "
    xSql = xSql & "   AND [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "

    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWorkUriageKubunRenkei(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWorkUriageKubunRenkei = True
    Case Else
        'SQL_NG
        afDeleteWorkUriageKubunRenkei = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afDeleteWorkNebikiKubunJounalize()
'************************************************************************
'*  関数名      : afDeleteWorkNebikiKubunJounalize
'*  機能概要    : ワークテーブル内のデータ事前削除（売上区分親処理）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    
    afDeleteWorkNebikiKubunJounalize = false
    If Not afDeleteWorkNebikiKubun() Then
        Exit Function
    End If
    If Not afDeleteWorkNebikiKubun2() Then
        Exit Function
    End If
    If Not afDeleteWorkNebikiKubunRenkei() Then
        Exit Function
    End If
    afDeleteWorkNebikiKubunJounalize = true
End Function


Function afDeleteWorkNebikiKubun()
'************************************************************************
'*  関数名      : afDeleteWorkNebikiKubun
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWorkNebikiKubun = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_値引区分] "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [SessionID] = ? "
    xSql = xSql & "   AND [作成日時] = ? "
    xSql = xSql & "   AND [サーバー名] = ? "
    xSql = xSql & "   AND [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "

    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWorkNebikiKubun(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWorkNebikiKubun = True
    Case Else
        'SQL_NG
        afDeleteWorkNebikiKubun = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afDeleteWorkNebikiKubun2()
'************************************************************************
'*  関数名      : afDeleteWorkNebikiKubun2
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWorkNebikiKubun2 = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_値引区分2] "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [SessionID] = ? "
    xSql = xSql & "   AND [作成日時] = ? "
    xSql = xSql & "   AND [サーバー名] = ? "
    xSql = xSql & "   AND [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "

    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWorkNebikiKubun2(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWorkNebikiKubun2 = True
    Case Else
        'SQL_NG
        afDeleteWorkNebikiKubun2 = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afDeleteWorkNebikiKubunRenkei()
'************************************************************************
'*  関数名      : afDeleteWorkNebikiKubunRenkei
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWorkNebikiKubunRenkei = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_値引区分連携] "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [SessionID] = ? "
    xSql = xSql & "   AND [作成日時] = ? "
    xSql = xSql & "   AND [サーバー名] = ? "
    xSql = xSql & "   AND [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "

    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWorkNebikiKubunRenkei(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWorkNebikiKubunRenkei = True
    Case Else
        'SQL_NG
        afDeleteWorkNebikiKubunRenkei = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afDeleteWorkTaxTypeJounalize()
'************************************************************************
'*  関数名      : afDeleteWorkTaxTypeJounalize
'*  機能概要    : ワークテーブル内のデータ事前削除（税種類親処理）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    
    afDeleteWorkTaxTypeJounalize = false
    If Not afDeleteWorkTaxType() Then
        Exit Function
    End If
    afDeleteWorkTaxTypeJounalize = true
End Function

Function afDeleteWorkTaxType()
'************************************************************************
'*  関数名      : afDeleteWorkTaxType
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteWorkTaxType = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_売上ﾃﾞｰﾀ取込_税種類設定] "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [AspitID] = ? "
    xSql = xSql & "   AND [作成日時] = ? "
    xSql = xSql & "   AND [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    xSql = xSql & "   AND [POS種別] = ? "

    Call xParameterList.AddVarchar(apstrAspitID, 60)        'AspitID, varchar(60)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteWorkTaxType(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteWorkTaxType = True
    Case Else
        'SQL_NG
        afDeleteWorkTaxType = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWorkKanri_FromMaster(byval vKigyoCd, byval vTenpoCd, byval vPosType)
'************************************************************************
'*  関数名      : afInsertWorkKanri_FromMaster
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : vKigyoCd：作成対象の企業CD
'*              : vTenpoCd：作成対象の店舗CD
'*              : vPosType：作成対象のPOS種別
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 【修正POINT：実績項目追加】
'*                【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.6.26  No.16_077 売上取込エラー改善（POSCUBE) by 吉村み
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWorkKanri_FromMaster = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_売上ﾃﾞｰﾀ取込管理( "
    xSql = xSql & "  SessionID "
    xSql = xSql & "  , 作成日時 "
    xSql = xSql & "  , サーバー名 "
    xSql = xSql & "  , 企業CD "
    xSql = xSql & "  , 店舗CD "
    xSql = xSql & "  , POS種別 "
    xSql = xSql & "  , 端末番号 "
    xSql = xSql & "  , POS企業CD "
    xSql = xSql & "  , 値引区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別税ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別税ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾁｹｯﾄ税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , 個別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 個別企業受信ﾊﾟｽ "
    xSql = xSql & "  , ﾃﾝﾎﾟｽﾌﾗｸﾞ "
    xSql = xSql & "  , NECACT部門使用区分 "
    xSql = xSql & "  , 時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , INOUT取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称 "
    xSql = xSql & "  , 営業日合算ﾌﾗｸﾞ "
    xSql = xSql & "  , 店舗ﾒﾆｭｰ取込方法 "
    xSql = xSql & "  , 個別結果送信ﾒｰﾙｱﾄﾞﾚｽ "
    xSql = xSql & "  , 上書ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ "
    xSql = xSql & "  , NEC合計値引401取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 券売機設置台数 "
    xSql = xSql & "  , 営業開始時刻 "
    xSql = xSql & "  , 営業時刻区分 "
    xSql = xSql & "  , ﾒﾆｭｰCD取得元区分 "
    xSql = xSql & "  , ｻｰﾊﾞ優先ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別客層取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 支払明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 値引明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾁｹｯﾄ売上取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 取消明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上速報取込ﾌﾗｸﾞ "
    xSql = xSql & "  , TECﾌﾘｰ1集計区分 "
    xSql = xSql & "  , TECﾌﾘｰ2集計区分 "
    xSql = xSql & "  , TECﾌﾘｰ3集計区分 "
    xSql = xSql & "  , TECﾒﾆｭｰ別ﾌﾘｰ集計区分 "
    xSql = xSql & "  , TEC売上税抜計算 "
    xSql = xSql & "  , TEC売上税抜計算端数処理区分 "
    xSql = xSql & "  , poscube軽減税率対応ﾌﾗｸﾞ "
    xSql = xSql & "  , 項目説明 "
    xSql = xSql & "  , 消費税端数処理 "
    xSql = xSql & "  , ﾏｽﾀﾃﾞｰﾀ連携済ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上日判断基準日時 "
    xSql = xSql & "  , 売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ " 
    xSql = xSql & "  , ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ " 
    xSql = xSql & "  , 日報単品値割引ﾌﾗｸﾞ "
    xSql = xSql & ") "
    xSql = xSql & "SELECT TOP 1 "
    xSql = xSql & "  ? AS SessionID "
    xSql = xSql & "  , ? AS 作成日時 "
    xSql = xSql & "  , ? AS サーバー名 "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    xSql = xSql & "  , 企業CD "
    xSql = xSql & "  , ? AS 店舗CD "
    Call xParameterList.AddNumeric(vTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)、店舗CDは「全店設定」の場合はねじ変えるため引き継ぎ店舗CD
    xSql = xSql & "  , POS種別 "
    xSql = xSql & "  , 端末番号 "
    xSql = xSql & "  , POS企業CD "
    xSql = xSql & "  , 値引区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別税ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別税ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾁｹｯﾄ税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , 個別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 個別企業受信ﾊﾟｽ "
    xSql = xSql & "  , ﾃﾝﾎﾟｽﾌﾗｸﾞ "
    xSql = xSql & "  , NECACT部門使用区分 "
    xSql = xSql & "  , 時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , INOUT取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称 "
    xSql = xSql & "  , 営業日合算ﾌﾗｸﾞ "
    xSql = xSql & "  , 店舗ﾒﾆｭｰ取込方法 "
    xSql = xSql & "  , 個別結果送信ﾒｰﾙｱﾄﾞﾚｽ "
    xSql = xSql & "  , 上書ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ "
    xSql = xSql & "  , NEC合計値引401取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 券売機設置台数 "
    xSql = xSql & "  , 営業開始時刻 "
    xSql = xSql & "  , 営業時刻区分 "
    xSql = xSql & "  , ﾒﾆｭｰCD取得元区分 "
    xSql = xSql & "  , ｻｰﾊﾞ優先ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別客層取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 支払明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 値引明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾁｹｯﾄ売上取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 取消明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上速報取込ﾌﾗｸﾞ "
    xSql = xSql & "  , TECﾌﾘｰ1集計区分 "
    xSql = xSql & "  , TECﾌﾘｰ2集計区分 "
    xSql = xSql & "  , TECﾌﾘｰ3集計区分 "
    xSql = xSql & "  , TECﾒﾆｭｰ別ﾌﾘｰ集計区分 "
    xSql = xSql & "  , TEC売上税抜計算 "
    xSql = xSql & "  , TEC売上税抜計算端数処理区分 "
    xSql = xSql & "  , poscube軽減税率対応ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(項目説明, '') AS 項目説明 "
    xSql = xSql & "  , 消費税端数処理 "
    xSql = xSql & "  , ﾏｽﾀﾃﾞｰﾀ連携済ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上日判断基準日時 "
    xSql = xSql & "  , 売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ " 
    xSql = xSql & "  , ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 日報単品値割引ﾌﾗｸﾞ "
    xSql = xSql & "FROM " & afGetSqlKanriByPosType(vPosType) & " TBL_管理 "
    xSql = xSql & "WHERE "
    xSql = xSql & "  企業CD = ? "
    xSql = xSql & "  AND 店舗CD IN (0, ?) "
    xSql = xSql & "  AND POS種別 = ? "
    xSql = xSql & "ORDER BY TBL_管理.店舗CD DESC "
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(vTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(vPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkKanri_FromMaster(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkKanri_FromMaster = True
    Case Else
        'SQL_NG
        afInsertWorkKanri_FromMaster = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertWorkKanri_FromWork()
'************************************************************************
'*  関数名      : afInsertWorkKanri_FromWork
'*  機能概要    : ワークテーブル更新（ワークから）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 【修正POINT：実績項目追加】
'*                【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWorkKanri_FromWork = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_売上ﾃﾞｰﾀ取込管理( "
    xSql = xSql & "  SessionID "
    xSql = xSql & "  , 作成日時 "
    xSql = xSql & "  , サーバー名 "
    xSql = xSql & "  , 企業CD "
    xSql = xSql & "  , 店舗CD "
    xSql = xSql & "  , POS種別 "
    xSql = xSql & "  , 端末番号 "
    xSql = xSql & "  , POS企業CD "
    xSql = xSql & "  , 値引区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別税ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別税ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾁｹｯﾄ税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , 個別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 個別企業受信ﾊﾟｽ "
    xSql = xSql & "  , ﾃﾝﾎﾟｽﾌﾗｸﾞ "
    xSql = xSql & "  , NECACT部門使用区分 "
    xSql = xSql & "  , 時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , INOUT取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称 "
    xSql = xSql & "  , 営業日合算ﾌﾗｸﾞ "
    xSql = xSql & "  , 店舗ﾒﾆｭｰ取込方法 "
    xSql = xSql & "  , 個別結果送信ﾒｰﾙｱﾄﾞﾚｽ "
    xSql = xSql & "  , 上書ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ "
    xSql = xSql & "  , NEC合計値引401取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 券売機設置台数 "
    xSql = xSql & "  , 営業開始時刻 "
    xSql = xSql & "  , 営業時刻区分 "
    xSql = xSql & "  , ﾒﾆｭｰCD取得元区分 "
    xSql = xSql & "  , ｻｰﾊﾞ優先ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別客層取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 支払明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 値引明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾁｹｯﾄ売上取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 取消明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上速報取込ﾌﾗｸﾞ "
    xSql = xSql & "  , TECﾌﾘｰ1集計区分 "
    xSql = xSql & "  , TECﾌﾘｰ2集計区分 "
    xSql = xSql & "  , TECﾌﾘｰ3集計区分 "
    xSql = xSql & "  , TECﾒﾆｭｰ別ﾌﾘｰ集計区分 "
    xSql = xSql & "  , TEC売上税抜計算 "
    xSql = xSql & "  , TEC売上税抜計算端数処理区分 "
    xSql = xSql & "  , poscube軽減税率対応ﾌﾗｸﾞ "
    xSql = xSql & "  , 項目説明 "
    xSql = xSql & "  , 消費税端数処理 "
    xSql = xSql & "  , ﾏｽﾀﾃﾞｰﾀ連携済ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上日判断基準日時 "
    xSql = xSql & "  , 売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ "  
    xSql = xSql & "  , ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ "  
    xSql = xSql & "  , 日報単品値割引ﾌﾗｸﾞ  "
    xSql = xSql & ") "
    xSql = xSql & "VALUES ( "
    xSql = xSql & "   ? " 'SessionID
    Call xParameterList.AddVarchar(apstrSetKanri(P_CON_IDX_WORKKANRI_SESSIONID                     ), 20)
    xSql = xSql & " , ? " '作成日時
    Call xParameterList.AddVarchar(apstrSetKanri(P_CON_IDX_WORKKANRI_CREATEDATE                    ), 19)
    xSql = xSql & " , ? " 'サーバ名
    Call xParameterList.AddVarchar(apstrSetKanri(P_CON_IDX_WORKKANRI_SERVERNAME                    ), 20)
    xSql = xSql & " , ? " '企業CD
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_KIGYOCD                       ), 8, 0)
    xSql = xSql & " , ? " '店舗CD
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_TENPOCD                       ), 4, 0)
    xSql = xSql & " , ? " 'POS種別
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_POSTYPE                       ), 2, 0)
    If aplngPosType = P_CON_POSTYPE_DEJIJAPAN And apstrSetKanri(P_CON_IDX_WORKKANRI_TANMATSU_NO) = "" Then
        'デジジャパンで端末番号に指定がない場合、「NULL」をセット
        xSql = xSql & " , NULL " '端末番号
    Else
        xSql = xSql & " , ? " '端末番号
        Call xParameterList.AddVarchar(apstrSetKanri(P_CON_IDX_WORKKANRI_TANMATSU_NO                   ), 32)
    End If
    xSql = xSql & " , ? " 'POS企業CD
    Call xParameterList.AddVarchar(apstrSetKanri(P_CON_IDX_WORKKANRI_POSKIGYOCD                    ), 20)
    xSql = xSql & " , ? " '値引区分ﾏｽﾀ取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_NEBIKIMASTER_RCV              ), 1, 0)
    xSql = xSql & " , ? " '売上区分ﾏｽﾀ取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_URIAGEMASTER_RCV              ), 1, 0)
    xSql = xSql & " , ? " 'ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_MENUMASTER_RCV                ), 1, 0)
    xSql = xSql & " , ? " 'ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_MENUBUMONMASTER_RCV           ), 1, 0)
    xSql = xSql & " , ? " '客層ﾏｽﾀ取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKUSOMASTER_RCV             ), 1, 0)
    xSql = xSql & " , ? " 'ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_CREDITMASTER_RCV              ), 1, 0)
    xSql = xSql & " , ? " 'ﾒﾆｭｰ別税ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_MENU_TAX                      ), 1, 0)
    xSql = xSql & " , ? " 'ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_MENU_DISCOUNTSEPARATE         ), 1, 0)
    xSql = xSql & " , ? " '時間別税抜ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_TIME_TAX                      ), 1, 0)
    xSql = xSql & " , ? " '時間別単品値引ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_TIME_DISCOUNTSEPARATE         ), 1, 0)
    xSql = xSql & " , ? " '時間別席料ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_TIME_SEATCHARGE               ), 1, 0)
    xSql = xSql & " , ? " '時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_TIME_SERVICE                  ), 1, 0)
    xSql = xSql & " , ? " '時間別値引ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_TIME_DISCOUNTPAY              ), 1, 0)
    xSql = xSql & " , ? " '客層別税ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKU_TAX                     ), 1, 0)
    xSql = xSql & " , ? " '客層別単品値引ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKU_DISCOUNTSEPARATE        ), 1, 0)
    xSql = xSql & " , ? " '客層別席料ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKU_SEATCHARGE              ), 1, 0)
    xSql = xSql & " , ? " '客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKU_SERVICE                 ), 1, 0)
    xSql = xSql & " , ? " '客層別値引ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKU_DISCOUNTPAY             ), 1, 0)
    xSql = xSql & " , ? " 'ﾁｹｯﾄ税抜ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_TICKETTAX                     ), 1, 0)
    xSql = xSql & " , ? " '個別取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_KOBETSUTORIKOMI               ), 1, 0)
    xSql = xSql & " , ? " '個別企業受信ﾊﾟｽ
    Call xParameterList.AddVarchar(apstrSetKanri(P_CON_IDX_WORKKANRI_KOBETSUKIGYOPATH              ), 50)
    xSql = xSql & " , ? " 'ﾃﾝﾎﾟｽﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_TENPOS                        ), 1, 0)
    xSql = xSql & " , ? " 'NECACT部門使用区分
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_NECACTUSE                     ), 1, 0)
    xSql = xSql & " , ? " '時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_JIKANMENUJISSEKI_RCV          ), 1, 0)
    xSql = xSql & " , ? " 'INOUT取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_INOUT_RCV                     ), 1, 0)
    xSql = xSql & " , ? " 'ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD
    Call xParameterList.AddVarchar(apstrSetKanri(P_CON_IDX_WORKKANRI_TAKEOUT_MENUCD                ), 100)
    xSql = xSql & " , ? " 'ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD
    Call xParameterList.AddVarchar(apstrSetKanri(P_CON_IDX_WORKKANRI_TAKEOUT_REPLACECD             ), 20)
    xSql = xSql & " , ? " 'ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称
    Call xParameterList.AddVarchar(apstrSetKanri(P_CON_IDX_WORKKANRI_TAKEOUT_MENUNAME              ), 50)
    xSql = xSql & " , ? " '営業日合算ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_EIGYOBI_GASSAN                ), 1, 0)
    xSql = xSql & " , ? " '店舗ﾒﾆｭｰ取込方法
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_WAYOF_MENURCV                 ), 1, 0)
    xSql = xSql & " , ? " '個別結果送信ﾒｰﾙｱﾄﾞﾚｽ
    Call xParameterList.AddVarchar(apstrSetKanri(P_CON_IDX_WORKKANRI_KOBETSUMAILADDRESS            ), 50)
    xSql = xSql & " , ? " '上書ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_OVERWRITE                     ), 1, 0)
    xSql = xSql & " , ? " 'ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_MENUMASTER_DIFF               ), 1, 0)
    xSql = xSql & " , ? " 'NEC合計値引401取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_NEC401DISCOUNT                ), 1, 0)
    xSql = xSql & " , ? " '時間別取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_JIKAN_RCV                     ), 1, 0)
    xSql = xSql & " , ? " 'ﾒﾆｭｰ別取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_MENUBETSU_RCV                 ), 1, 0)
    xSql = xSql & " , ? " '客層別取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_KYAKUSOJISSEKI_RCV            ), 1, 0)
    xSql = xSql & " , ? " '券売機設置台数
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_TICKETMACHINE_COUNT           ), 2, 0)
    xSql = xSql & " , ? " '営業開始時刻
    Call xParameterList.AddVarchar(apstrSetKanri(P_CON_IDX_WORKKANRI_OPENTIME                      ), 5)
    xSql = xSql & " , ? " '営業時刻区分
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_OPENTIME_KUBUN                ), 1, 0)
    xSql = xSql & " , ? " 'ﾒﾆｭｰCD取得元区分
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_MENUCD_SHUTOKUMOTO_KUBUN      ), 1, 0)
    xSql = xSql & " , ? " 'ｻｰﾊﾞ優先ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_SERVERPRIORITY                ), 1, 0)
    xSql = xSql & " , ? " '時間別客層取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_JIKAN_KYAKUSO                 ), 1, 0)
    xSql = xSql & " , ? " '支払明細取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_MEISAI_PAY                    ), 1, 0)
    xSql = xSql & " , ? " '値引明細取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_MEISAI_DISCOUNT               ), 1, 0)
    xSql = xSql & " , ? " 'ﾁｹｯﾄ売上取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_TICKETURIAGE                  ), 1, 0)
    xSql = xSql & " , ? " 'ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_CREDITURIAGE                  ), 1, 0)
    xSql = xSql & " , ? " '取消明細取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_TORIKESHI                     ), 1, 0)
    xSql = xSql & " , ? " '売上速報取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_SOKUHOU                       ), 1, 0)
    xSql = xSql & " , ? " 'TECﾌﾘｰ1集計区分
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_TECFREE1SHUKEIKUBUN           ), 1, 0)
    xSql = xSql & " , ? " 'TECﾌﾘｰ2集計区分
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_TECFREE2SHUKEIKUBUN           ), 1, 0)
    xSql = xSql & " , ? " 'TECﾌﾘｰ3集計区分
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_TECFREE3SHUKEIKUBUN           ), 1, 0)
    xSql = xSql & " , ? " 'TECﾒﾆｭｰ別ﾌﾘｰ集計区分
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_TECMENUFREESHUKEIKUBUN        ), 1, 0)
    xSql = xSql & " , ? " 'TEC売上税抜計算
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_TEC_URIAGE_TAX_CALC           ), 1, 0)
    xSql = xSql & " , ? " 'TEC売上税抜計算端数処理区分
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_TEC_URIAGE_TAX_CALC_HASU_KUBUN), 1, 0)
    xSql = xSql & " , ? " 'poscube軽減税率対応ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_POSCUBE_REDUCED_TAX_RATE_FLAG ), 1, 0)
    xSql = xSql & " , ? " '項目説明
    Call xParameterList.AddVarchar(apstrSetKanri(P_CON_IDX_WORKKANRI_EXPLANATION                   ), 200)
    xSql = xSql & " , ? " '消費税端数処理
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_TAX_HASUSYORI                 ), 1, 0)
    xSql = xSql & " , ? " 'ﾏｽﾀﾃﾞｰﾀ連携済ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_MASTER_DATA_RENKEIZUMI        ), 1, 0)
    xSql = xSql & " , ? " '売上日判断基準日時
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_URIAGE_BASE_DATETIME ), 1, 0)
    xSql = xSql & " , ? " '売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_URIAGETICKETMASTER_RCV ), 1, 0)
    xSql = xSql & " , ? " 'ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_MENUGROUPMASTER_RCV ), 1, 0)
    xSql = xSql & " , ? " '日報単品値割引ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetKanri(P_CON_IDX_WORKKANRI_TANPIN_DISCOUNT_FLAG), 1, 0)
    xSql = xSql & " ) "
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkKanri_FromWork(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkKanri_FromWork = True
    Case Else
        'SQL_NG
        afInsertWorkKanri_FromWork = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

    
Function afInsertWorkKanri_Blank()
'************************************************************************
'*  関数名      : afInsertWorkKanri_Blank
'*  機能概要    : 空白データを登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWorkKanri_Blank = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_売上ﾃﾞｰﾀ取込管理( "
    xSql = xSql & "  SessionID "
    xSql = xSql & "  , 作成日時 "
    xSql = xSql & "  , サーバー名 "
    xSql = xSql & "  , 企業CD "
    xSql = xSql & "  , POS種別 "
    xSql = xSql & "  , 端末番号 "
    xSql = xSql & "  , 営業開始時刻 "
    xSql = xSql & ") "
    xSql = xSql & "VALUES ( "
    xSql = xSql & "   ? " 'SessionID
    xSql = xSql & " , ? " '作成日時
    xSql = xSql & " , ? " 'サーバ名
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    xSql = xSql & " , 0 " '企業CD
    xSql = xSql & " , -1 " 'POS種別
    xSql = xSql & " , '' " '端末番号
    xSql = xSql & " , '' " '営業開始時刻
    xSql = xSql & " ) "

    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkKanri_Blank(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkKanri_Blank = True
    Case Else
        'SQL_NG
        afInsertWorkKanri_Blank = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWorkFuka_FromMasterFuka(byval vKigyoCd, byval vTenpoCd, byval vPosType)
'************************************************************************
'*  関数名      : afInsertWorkFuka_FromMasterFuka
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : vKigyoCd：作成対象の企業CD
'*              : vTenpoCd：作成対象の店舗CD
'*              : vPosType：作成対象のPOS種別
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWorkFuka_FromMasterFuka = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_売上ﾃﾞｰﾀ取込管理_付加情報( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD]  "
    xSql = xSql & "      ,[店舗CD]  "
    xSql = xSql & "      ,[POS種別]  "
    xSql = xSql & "      ,[ﾒｰｶｰCD]  "
    xSql = xSql & "      ,[POS機種名]  "
    xSql = xSql & "      ,[経路CD]  "
    xSql = xSql & "      ,[ﾛｸﾞｲﾝID]  "
    xSql = xSql & "      ,[ﾊﾟｽﾜｰﾄﾞ]  "
    xSql = xSql & "      ,[ﾌｫﾙﾀﾞﾊﾟｽ]  "
    xSql = xSql & "      ,[店舗説明]  "
    xSql = xSql & "      ,[集信終了日]  "
    xSql = xSql & "      ,[速報ﾃﾞｰﾀ受信ﾊﾟｽ] "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系] "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称] "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価] "
    xSql = xSql & "      ,[税種類設定ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[新税種類開始日] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT ? AS SessionID "
    xSql = xSql & "      ,? AS 作成日時"
    xSql = xSql & "      ,? AS サーバー名 "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    xSql = xSql & "      ,TBL_付加.[企業CD] "
    xSql = xSql & "      ,TBL_付加.[店舗CD] "
    xSql = xSql & "      ,TBL_付加.[POS種別] "
    xSql = xSql & "      ,TBL_付加.[ﾒｰｶｰCD] "
    xSql = xSql & "      ,TBL_付加.[POS機種名] "
    xSql = xSql & "      ,TBL_付加.[経路CD] "
    xSql = xSql & "      ,CASE WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND "
    xSql = xSql & "                 TBL_経路.通信種類   = " & P_CON_TSUSHIN_FTP & " AND "
    xSql = xSql & "                 TBL_経路.設定単位   = " & P_CON_CONFIG_BY_KIGYO
    xSql = xSql & "                 THEN ISNULL(TBL_FTP企業.FTP_ﾕｰｻﾞID, ISNULL(TBL_FTP企業保留.FTP_ﾕｰｻﾞID, TBL_経路.接続ﾕｰｻﾞID)) "
    xSql = xSql & "            ELSE TBL_付加.[ﾛｸﾞｲﾝID] END AS [ﾛｸﾞｲﾝID] "
    xSql = xSql & "      ,CASE WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND "
    xSql = xSql & "                 TBL_経路.通信種類   = " & P_CON_TSUSHIN_FTP & " AND "
    xSql = xSql & "                 TBL_経路.設定単位   = " & P_CON_CONFIG_BY_KIGYO
    xSql = xSql & "                 THEN ISNULL(TBL_FTP企業.FTP_ﾊﾟｽﾜｰﾄﾞ, ISNULL(TBL_FTP企業保留.FTP_ﾊﾟｽﾜｰﾄﾞ, TBL_経路.接続ﾊﾟｽﾜｰﾄﾞ)) "
    xSql = xSql & "            ELSE TBL_付加.[ﾊﾟｽﾜｰﾄﾞ] END AS [ﾊﾟｽﾜｰﾄﾞ] "
    xSql = xSql & "      ,CASE WHEN TBL_経路.PUTGET種類 = " & P_CON_PUTGETTYPE_GET & " AND "
    xSql = xSql & "                 TBL_経路.通信種類   = " & P_CON_TSUSHIN_FTP & " AND "
    xSql = xSql & "                 TBL_経路.設定単位   = " & P_CON_CONFIG_BY_KIGYO
    xSql = xSql & "                 THEN ISNULL(TBL_FTP企業.FTP_ﾌｫﾙﾀﾞﾊﾟｽ, ISNULL(TBL_FTP企業保留.FTP_ﾌｫﾙﾀﾞﾊﾟｽ, TBL_経路.対象ｻｰﾊﾞﾌｫﾙﾀﾞ)) "
    xSql = xSql & "            ELSE TBL_付加.[ﾌｫﾙﾀﾞﾊﾟｽ] END AS [ﾌｫﾙﾀﾞﾊﾟｽ] "
    xSql = xSql & "      ,TBL_付加.[店舗説明] "
    xSql = xSql & "      ,TBL_付加.[集信終了日] "
    xSql = xSql & "      ,TBL_付加.[速報ﾃﾞｰﾀ受信ﾊﾟｽ] "
    xSql = xSql & "      ,TBL_付加.[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系] "
    xSql = xSql & "      ,TBL_付加.[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称] "
    xSql = xSql & "      ,TBL_付加.[ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価] "
    xSql = xSql & "      ,TBL_付加.[税種類設定ﾌﾗｸﾞ] "
    xSql = xSql & "      ,TBL_付加.[新税種類開始日] "
    xSql = xSql & "FROM [M_売上ﾃﾞｰﾀ取込管理_付加情報] TBL_付加 WITH(NOLOCK) "
    xSql = xSql & "LEFT JOIN [MNT_売上ﾃﾞｰﾀ取込集信経路] TBL_経路 WITH(NOLOCK) "
    xSql = xSql & "  ON TBL_経路.経路CD = TBL_付加.経路CD "
    xSql = xSql & "LEFT JOIN (" & afGetSql_SettingKeiroFTP_ByKigyo(xParameterList, 0) & ") TBL_FTP企業 "
    xSql = xSql & "  ON TBL_FTP企業.企業CD = TBL_付加.企業CD "
    xSql = xSql & " AND TBL_FTP企業.経路CD = TBL_付加.経路CD "
    xSql = xSql & "LEFT JOIN (" & afGetSql_SettingKeiroFTP_ByKigyo(xParameterList, 1) & ") TBL_FTP企業保留 "
    xSql = xSql & "  ON TBL_FTP企業保留.企業CD = TBL_付加.企業CD "
    xSql = xSql & " AND TBL_FTP企業保留.経路CD = TBL_付加.経路CD "
    xSql = xSql & "WHERE  "
    xSql = xSql & "  TBL_付加.企業CD = ? "
    xSql = xSql & "  AND TBL_付加.店舗CD = ? "
    xSql = xSql & "  AND TBL_付加.POS種別 = ? "
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(vTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(vPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkFuka_FromMasterFuka(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkFuka_FromMasterFuka = True
    Case Else
        'SQL_NG
        afInsertWorkFuka_FromMasterFuka = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertWorkFuka_FromMasterKanri(byval vKigyoCd, byval vTenpoCd, byval vPosType)
'************************************************************************
'*  関数名      : afInsertWorkFuka_FromMasterKanri
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : vKigyoCd：作成対象の企業CD
'*              : vTenpoCd：作成対象の店舗CD
'*              : vPosType：作成対象のPOS種別
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWorkFuka_FromMasterKanri = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_売上ﾃﾞｰﾀ取込管理_付加情報( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD]  "
    xSql = xSql & "      ,[店舗CD]  "
    xSql = xSql & "      ,[POS種別]  "
    xSql = xSql & "      ,[ﾒｰｶｰCD]  "
    xSql = xSql & "      ,[POS機種名]  "
    xSql = xSql & "      ,[経路CD]  "
    xSql = xSql & "      ,[ﾛｸﾞｲﾝID]  "
    xSql = xSql & "      ,[ﾊﾟｽﾜｰﾄﾞ]  "
    xSql = xSql & "      ,[ﾌｫﾙﾀﾞﾊﾟｽ]  "
    xSql = xSql & "      ,[店舗説明]  "
    xSql = xSql & "      ,[集信終了日]  "
    xSql = xSql & "      ,[速報ﾃﾞｰﾀ受信ﾊﾟｽ] "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系] "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称] "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価] "
    xSql = xSql & "      ,[税種類設定ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[新税種類開始日] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT ? AS SessionID "
    xSql = xSql & "      ,? AS 作成日時"
    xSql = xSql & "      ,? AS サーバー名 "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[POS種別] "
    xSql = xSql & "      ,0 AS [ﾒｰｶｰCD] "
    xSql = xSql & "      ,'' AS [POS機種名] "
    xSql = xSql & "      ,0 AS [経路CD] "
    xSql = xSql & "      ,'' AS [ﾛｸﾞｲﾝID] "
    xSql = xSql & "      ,'' AS [ﾊﾟｽﾜｰﾄﾞ] "
    xSql = xSql & "      ,'' AS [ﾌｫﾙﾀﾞﾊﾟｽ] "
    xSql = xSql & "      ,'' AS [店舗説明] "
    xSql = xSql & "      ,'' AS [集信終了日] "
    xSql = xSql & "      ,'' AS [速報ﾃﾞｰﾀ受信ﾊﾟｽ] "
    xSql = xSql & "      ,1 AS [ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系] "    '※ｻｰﾊﾞ優先ﾌﾗｸﾞ詳細項目について、非表示の項目が0で登録されないように初期値は1とする
    xSql = xSql & "      ,1 AS [ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称] "
    xSql = xSql & "      ,1 AS [ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価] "
    xSql = xSql & "      ,0 AS [税種類設定ﾌﾗｸﾞ] "
    xSql = xSql & "      ,'9999/99/99' AS [新税種類開始日] "
    xSql = xSql & "FROM " & afGetSqlKanriByPosType(vPosType) & " TBL_管理 "
    xSql = xSql & "WHERE  "
    xSql = xSql & "  企業CD = ? "
    xSql = xSql & "  AND 店舗CD = ? "
    xSql = xSql & "  AND POS種別 = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(vTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(vPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkFuka_FromMasterKanri(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkFuka_FromMasterKanri = True
    Case Else
        'SQL_NG
        afInsertWorkFuka_FromMasterKanri = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertWorkFuka_FromWork()
'************************************************************************
'*  関数名      : afInsertWorkFuka_FromWork
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWorkFuka_FromWork = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_売上ﾃﾞｰﾀ取込管理_付加情報( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD]  "
    xSql = xSql & "      ,[店舗CD]  "
    xSql = xSql & "      ,[POS種別]  "
    xSql = xSql & "      ,[ﾒｰｶｰCD]  "
    xSql = xSql & "      ,[POS機種名]  "
    xSql = xSql & "      ,[経路CD]  "
    xSql = xSql & "      ,[ﾛｸﾞｲﾝID]  "
    xSql = xSql & "      ,[ﾊﾟｽﾜｰﾄﾞ]  "
    xSql = xSql & "      ,[ﾌｫﾙﾀﾞﾊﾟｽ]  "
    xSql = xSql & "      ,[店舗説明]  "
    xSql = xSql & "      ,[集信終了日]  "
    xSql = xSql & "      ,[速報ﾃﾞｰﾀ受信ﾊﾟｽ]  "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系]  "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称]  "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価]  "
    xSql = xSql & "      ,[税種類設定ﾌﾗｸﾞ]  "
    xSql = xSql & "      ,[新税種類開始日]  "
    xSql = xSql & ") "
    xSql = xSql & "VALUES ("
    xSql = xSql & "   ? " 'SessionID
    Call xParameterList.AddVarchar(apstrSetFuka(P_CON_IDX_WORKFUKA_SESSIONID              ), 20)
    xSql = xSql & " , ? " '作成日時
    Call xParameterList.AddVarchar(apstrSetFuka(P_CON_IDX_WORKFUKA_CREATEDATE             ), 19)
    xSql = xSql & " , ? " 'サーバ名
    Call xParameterList.AddVarchar(apstrSetFuka(P_CON_IDX_WORKFUKA_SERVERNAME             ), 20)
    xSql = xSql & " , ? " '企業CD
    Call xParameterList.AddNumeric(apstrSetFuka(P_CON_IDX_WORKFUKA_KIGYOCD                ), 8, 0)
    xSql = xSql & " , ? " '店舗CD
    Call xParameterList.AddNumeric(apstrSetFuka(P_CON_IDX_WORKFUKA_TENPOCD                ), 4, 0)
    xSql = xSql & " , ? " 'POS種別
    Call xParameterList.AddNumeric(apstrSetFuka(P_CON_IDX_WORKFUKA_POSTYPE                ), 2, 0)
    xSql = xSql & " , ? " 'ﾒｰｶｰCD
    Call xParameterList.AddNumeric(apstrSetFuka(P_CON_IDX_WORKFUKA_MAKERCD                ), 2, 0)
    xSql = xSql & " , ? " 'POS機種名
    Call xParameterList.AddVarchar(apstrSetFuka(P_CON_IDX_WORKFUKA_POSNAME                ), 50)
    xSql = xSql & " , ? " '経路CD
    Call xParameterList.AddNumeric(apstrSetFuka(P_CON_IDX_WORKFUKA_KEIROCD                ), 3, 0)
    xSql = xSql & " , ? " 'ﾛｸﾞｲﾝID
    Call xParameterList.AddVarchar(apstrSetFuka(P_CON_IDX_WORKFUKA_LOGINID                ), 50)
    xSql = xSql & " , ? " 'ﾊﾟｽﾜｰﾄﾞ
    Call xParameterList.AddVarchar(apstrSetFuka(P_CON_IDX_WORKFUKA_PASSWORD               ), 50)
    xSql = xSql & " , ? " 'ﾌｫﾙﾀﾞﾊﾟｽ
    Call xParameterList.AddVarchar(apstrSetFuka(P_CON_IDX_WORKFUKA_FOLDERPATH             ), 100)
    xSql = xSql & " , ? " '店舗説明
    Call xParameterList.AddVarchar(apstrSetFuka(P_CON_IDX_WORKFUKA_TENPO_EXPLANATION      ), 200)
    xSql = xSql & " , ? " '集信終了日
    Call xParameterList.AddVarchar(apstrSetFuka(P_CON_IDX_WORKFUKA_SHUSHINENDDAY          ), 10)
    xSql = xSql & " , ? " '速報ﾃﾞｰﾀ受信ﾊﾟｽ
    Call xParameterList.AddVarchar(apstrSetFuka(P_CON_IDX_WORKFUKA_SOKUHOUDATAPATH        ), 50)
    xSql = xSql & " , ? " 'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系
    Call xParameterList.AddNumeric(apstrSetFuka(P_CON_IDX_WORKFUKA_SERVERPRIORITY_TAIKEI  ), 1, 0)
    xSql = xSql & " , ? " 'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称
    Call xParameterList.AddNumeric(apstrSetFuka(P_CON_IDX_WORKFUKA_SERVERPRIORITY_MEISHO  ), 1, 0)
    xSql = xSql & " , ? " 'ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価
    Call xParameterList.AddNumeric(apstrSetFuka(P_CON_IDX_WORKFUKA_SERVERPRIORITY_GENKA   ), 1, 0)
    xSql = xSql & " , ? " '税種類設定ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetFuka(P_CON_IDX_WORKFUKA_TAX_TYPE_SET_FLAG      ), 1, 0)
    xSql = xSql & " , ? " '新税種類開始日
    Call xParameterList.AddVarchar(apstrSetFuka(P_CON_IDX_WORKFUKA_NEW_TAX_TYPE_START_DATE), 10)
    xSql = xSql & " )" 
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkFuka_FromWork(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkFuka_FromWork = True
    Case Else
        'SQL_NG
        afInsertWorkFuka_FromWork = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertWorkFuka_Blank()
'************************************************************************
'*  関数名      : afInsertWorkFuka_Blank
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWorkFuka_Blank = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_売上ﾃﾞｰﾀ取込管理_付加情報( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[POS種別] "
    xSql = xSql & ") "
    xSql = xSql & "VALUES ( "
    xSql = xSql & "   ? " 'SessionID
    xSql = xSql & " , ? " '作成日時
    xSql = xSql & " , ? " 'サーバ名
    xSql = xSql & " , 0 " '企業CD
    xSql = xSql & " , -1 " 'POS種別
    xSql = xSql & " ) "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkFuka_FromMasterKanri(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkFuka_Blank = True
    Case Else
        'SQL_NG
        afInsertWorkFuka_Blank = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertWorkUriageKubunJounalize()
'************************************************************************
'*  関数名      : afInsertWorkUriageKubunJounalize
'*  機能概要    : 売上区分ワークを登録の振り分け処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdx
    afInsertWorkUriageKubunJounalize = false 
     
    If aplngUriageUsed = 0 Then
        '登録データなし
        afInsertWorkUriageKubunJounalize = true 
        exit Function
    End If
    
    Call csOutputLogDebug("afInsertWorkUriageKubunJounalize(tourokuLoad_meisai.asp)", "apstrSetUriageKubun_UBound:" & UBound(apstrSetUriageKubun, 2) , agblnDebugMode)

    For xIdx = 0 To UBound(apstrSetUriageKubun, 2)
        '20以下なら売上区分、そうでなければ売上区分2
        If apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_URIAGEKUBUNCD, xIdx) <= P_CON_URIAGEKUBUNCD_MAX Then
            If Not afInsertWorkUriageKubun(xIdx) Then
                Exit Function
            End If
        Else
            If Not afInsertWorkUriageKubun2(xIdx) Then
                Exit Function
            End If
        End If
    Next

    If apRequestDataMap.GetLng("idGaibuRenkei", 0) = 2 Then
        For xIdx = 0 To UBound(apstrSetUriageRenkei, 2)
            If Not afInsertWorkUriageKubunRenkei(xIdx) Then
                Exit Function
            End If
        Next
    End If
    afInsertWorkUriageKubunJounalize = true 
End Function

Function afInsertWorkUriageKubunJounalizeCopyWith()
'************************************************************************
'*  関数名      : afInsertWorkUriageKubunJounalizeCopyWith
'*  機能概要    : 売上区分ワークを登録の振り分け処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    afInsertWorkUriageKubunJounalizeCopyWith = false 

    '20以下なら売上区分、そうでなければ売上区分2
    If Not afInsertWorkUriageKubunCopyWith() Then
        Exit Function
    End If
    If Not afInsertWorkUriageKubun2CopyWith() Then
        Exit Function
    End If

    '「外部連携有無」については、コピー元があるかどうかの判断で済ませるのでここでは不要
    If Not afInsertWorkUriageKubunRenkeiCopyWith() Then
        Exit Function
    End If
    afInsertWorkUriageKubunJounalizeCopyWith = true 
End Function



Function afInsertWorkUriageKubun(byval vIdx)
'************************************************************************
'*  関数名      : afInsertWorkUriageKubun
'*  機能概要    : 売上区分ワークを登録
'*  引数        : vIdx：画面表示行数（何行目か、０～）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWorkUriageKubun = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_売上区分( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD]  "
    xSql = xSql & "      ,[店舗CD]  "
    xSql = xSql & "      ,[売上区分CD]  "
    xSql = xSql & "      ,[売上区分]  "
    xSql = xSql & "      ,[支払項目名]  "
    xSql = xSql & "      ,[POS区分]  "
    xSql = xSql & "      ,[ﾁｹｯﾄCD]  "
    xSql = xSql & "      ,[優先順位]  "
    xSql = xSql & ") "
    xSql = xSql & "VALUES ("
    xSql = xSql & "   ? " 'SessionID
    Call xParameterList.AddVarchar(apstrSessionId     , 20)
    xSql = xSql & " , ? " '作成日時
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
    xSql = xSql & " , ? " 'サーバ名
    Call xParameterList.AddVarchar(apstrServerName    , 20)
    xSql = xSql & " , ? " '企業CD
    Call xParameterList.AddNumeric(apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_KIGYOCD      , vIdx), 8, 0)
    xSql = xSql & " , ? " '店舗CD
    Call xParameterList.AddNumeric(apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_TENPOCD      , vIdx), 4, 0)
    xSql = xSql & " , ? " '売上区分CD
    Call xParameterList.AddNumeric(apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_URIAGEKUBUNCD, vIdx), 4, 0)
    xSql = xSql & " , ? " '売上区分
    Call xParameterList.AddNumeric(apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_URIAGEKUBUN  , vIdx), 1, 0)
    xSql = xSql & " , ? " '支払項目名
    Call xParameterList.AddVarchar(apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_SHIHARAINAME , vIdx), 30)
    xSql = xSql & " , ? " 'POS区分
    Call xParameterList.AddNumeric(apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_POSKUBUN     , vIdx), 1, 0)
    xSql = xSql & " , ? " 'ﾁｹｯﾄCD
    Call xParameterList.AddNumeric(apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_TICKETCD     , vIdx), 4, 0)
    xSql = xSql & " , ? " '優先順位
    Call xParameterList.AddNumeric(apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_PRIORITY     , vIdx), 2, 0)
    xSql = xSql & " )" 

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkUriageKubun(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkUriageKubun = True
    Case Else
        'SQL_NG
        afInsertWorkUriageKubun = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWorkUriageKubun2(byval vIdx)
'************************************************************************
'*  関数名      : afInsertWorkUriageKubun2
'*  機能概要    : 売上区分2ワークを登録
'*  引数        : vIdx：画面表示行数（何行目か、０～）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWorkUriageKubun2 = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_売上区分2( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD]  "
    xSql = xSql & "      ,[店舗CD]  "
    xSql = xSql & "      ,[売上区分CD]  "
    xSql = xSql & "      ,[売上区分]  "
    xSql = xSql & "      ,[支払項目名]  "
    xSql = xSql & "      ,[POS区分]  "
    xSql = xSql & "      ,[ﾁｹｯﾄCD]  "
    xSql = xSql & "      ,[優先順位]  "
    xSql = xSql & ") "
    xSql = xSql & "VALUES ("
    xSql = xSql & "   ? " 'SessionID
    Call xParameterList.AddVarchar(apstrSessionId     , 20)
    xSql = xSql & " , ? " '作成日時
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
    xSql = xSql & " , ? " 'サーバ名
    Call xParameterList.AddVarchar(apstrServerName    , 20)
    xSql = xSql & " , ? " '企業CD
    Call xParameterList.AddNumeric(apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_KIGYOCD      , vIdx), 8, 0)
    xSql = xSql & " , ? " '店舗CD
    Call xParameterList.AddNumeric(apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_TENPOCD      , vIdx), 4, 0)
    xSql = xSql & " , ? " '売上区分CD
    Call xParameterList.AddNumeric(apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_URIAGEKUBUNCD, vIdx), 4, 0)
    xSql = xSql & " , ? " '売上区分
    Call xParameterList.AddNumeric(apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_URIAGEKUBUN  , vIdx), 1, 0)
    xSql = xSql & " , ? " '支払項目名
    Call xParameterList.AddVarchar(apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_SHIHARAINAME , vIdx), 30)
    xSql = xSql & " , ? " 'POS区分
    Call xParameterList.AddNumeric(apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_POSKUBUN     , vIdx), 1, 0)
    xSql = xSql & " , ? " 'ﾁｹｯﾄCD
    Call xParameterList.AddNumeric(apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_TICKETCD     , vIdx), 4, 0)
    xSql = xSql & " , ? " '優先順位
    Call xParameterList.AddNumeric(apstrSetUriageKubun(P_CON_IDX_URIAGEKUBUN_PRIORITY     , vIdx), 2, 0)
    xSql = xSql & " )" 

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkUriageKubun2(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkUriageKubun2 = True
    Case Else
        'SQL_NG
        afInsertWorkUriageKubun2 = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWorkUriageKubunRenkei(byval vIdx)
'************************************************************************
'*  関数名      : afInsertWorkUriageKubunRenkei
'*  機能概要    : 売上区分ワークを登録
'*  引数        : vIdx：画面表示行数（何行目か、０～）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWorkUriageKubunRenkei = False
    Call csOutputLogDebug("afInsertWorkUriageKubunRenkei(tourokuLoad_meisai.asp)", "vIdx = " & vIdx, agblnDebugMode)
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_売上区分連携( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD]  "
    xSql = xSql & "      ,[店舗CD]  "
    xSql = xSql & "      ,[売上区分CD]  "
    xSql = xSql & "      ,[POS種別]  "
    xSql = xSql & "      ,[外部システム売上コード]  "
    xSql = xSql & ") "
    xSql = xSql & "VALUES ("
    xSql = xSql & "   ? " 'SessionID
    Call xParameterList.AddVarchar(apstrSessionId     , 20)
    xSql = xSql & " , ? " '作成日時
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
    xSql = xSql & " , ? " 'サーバ名
    Call xParameterList.AddVarchar(apstrServerName    , 20)
    xSql = xSql & " , ? " '企業CD
    Call xParameterList.AddNumeric(apstrSetUriageRenkei(P_CON_IDX_URIAGERENKEI_KIGYOCD      , vIdx), 8, 0)
    xSql = xSql & " , ? " '店舗CD
    Call xParameterList.AddNumeric(apstrSetUriageRenkei(P_CON_IDX_URIAGERENKEI_TENPOCD      , vIdx), 4, 0)
    xSql = xSql & " , ? " '売上区分CD
    Call xParameterList.AddNumeric(apstrSetUriageRenkei(P_CON_IDX_URIAGERENKEI_URIAGEKUBUNCD, vIdx), 4, 0)
    xSql = xSql & " , ? " 'POS種別
    Call xParameterList.AddNumeric(apstrSetUriageRenkei(P_CON_IDX_URIAGERENKEI_POSTYPE      , vIdx), 2, 0)
    xSql = xSql & " , ? " '外部システム売上コード
    Call xParameterList.AddVarchar(apstrSetUriageRenkei(P_CON_IDX_URIAGERENKEI_GAIBUCD      , vIdx), 20)
    xSql = xSql & " )" 

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkUriageKubunRenkei(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkUriageKubunRenkei = True
    Case Else
        'SQL_NG
        afInsertWorkUriageKubunRenkei = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertWorkUriageKubunCopyWith()
'************************************************************************
'*  関数名      : afInsertWorkUriageKubunCopyWith
'*  機能概要    : 売上区分ワークを登録
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWorkUriageKubunCopyWith = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_売上区分( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD]  "
    xSql = xSql & "      ,[店舗CD]  "
    xSql = xSql & "      ,[売上区分CD]  "
    xSql = xSql & "      ,[売上区分]  "
    xSql = xSql & "      ,[支払項目名]  "
    xSql = xSql & "      ,[POS区分]  "
    xSql = xSql & "      ,[ﾁｹｯﾄCD]  "
    xSql = xSql & "      ,[優先順位]  "
    xSql = xSql & ") "
    xSql = xSql & " SELECT "
    xSql = xSql & "       ? AS [SessionID] "
    xSql = xSql & "      ,? AS [作成日時] "
    xSql = xSql & "      ,? AS [サーバー名] "
    xSql = xSql & "      ,? AS [企業CD]  "
    xSql = xSql & "      ,? AS [店舗CD]  "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "      ,[売上区分CD]  "
    xSql = xSql & "      ,[売上区分]  "
    xSql = xSql & "      ,[支払項目名]  "
    xSql = xSql & "      ,[POS区分]  "
    xSql = xSql & "      ,[ﾁｹｯﾄCD]  "
    xSql = xSql & "      ,[優先順位]  "
    xSql = xSql & " FROM M_売上区分 WITH(NOLOCK) "
    xSql = xSql & " WHERE  "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCdCopyWith, 8, 0)      '企業CD（コピー元）, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCdCopyWith, 4, 0)      '店舗CD（コピー元）, numeric(4, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkUriageKubunCopyWith(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkUriageKubunCopyWith = True
    Case Else
        'SQL_NG
        afInsertWorkUriageKubunCopyWith = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWorkUriageKubun2CopyWith()
'************************************************************************
'*  関数名      : afInsertWorkUriageKubun2CopyWith
'*  機能概要    : 売上区分2ワークを登録
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWorkUriageKubun2CopyWith = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_売上区分2( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD]  "
    xSql = xSql & "      ,[店舗CD]  "
    xSql = xSql & "      ,[売上区分CD]  "
    xSql = xSql & "      ,[売上区分]  "
    xSql = xSql & "      ,[支払項目名]  "
    xSql = xSql & "      ,[POS区分]  "
    xSql = xSql & "      ,[ﾁｹｯﾄCD]  "
    xSql = xSql & "      ,[優先順位]  "
    xSql = xSql & ") "
    xSql = xSql & " SELECT "
    xSql = xSql & "       ? AS [SessionID] "
    xSql = xSql & "      ,? AS [作成日時] "
    xSql = xSql & "      ,? AS [サーバー名] "
    xSql = xSql & "      ,? AS [企業CD]  "
    xSql = xSql & "      ,? AS [店舗CD]  "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "      ,[売上区分CD]  "
    xSql = xSql & "      ,[売上区分]  "
    xSql = xSql & "      ,[支払項目名]  "
    xSql = xSql & "      ,[POS区分]  "
    xSql = xSql & "      ,[ﾁｹｯﾄCD]  "
    xSql = xSql & "      ,[優先順位]  "
    xSql = xSql & " FROM M_売上区分2 WITH(NOLOCK) "
    xSql = xSql & " WHERE  "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCdCopyWith, 8, 0)      '企業CD（コピー元）, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCdCopyWith, 4, 0)      '店舗CD（コピー元）, numeric(4, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkUriageKubun2CopyWith(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkUriageKubun2CopyWith = True
    Case Else
        'SQL_NG
        afInsertWorkUriageKubun2CopyWith = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWorkUriageKubunRenkeiCopyWith()
'************************************************************************
'*  関数名      : afInsertWorkUriageKubunRenkeiCopyWith
'*  機能概要    : 売上区分ワークを登録
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWorkUriageKubunRenkeiCopyWith = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_売上区分連携( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD]  "
    xSql = xSql & "      ,[店舗CD]  "
    xSql = xSql & "      ,[売上区分CD]  "
    xSql = xSql & "      ,[POS種別]  "
    xSql = xSql & "      ,[外部システム売上コード]  "
    xSql = xSql & ") "
    xSql = xSql & " SELECT "
    xSql = xSql & "       ? AS [SessionID] "
    xSql = xSql & "      ,? AS [作成日時] "
    xSql = xSql & "      ,? AS [サーバー名] "
    xSql = xSql & "      ,? AS [企業CD]  "
    xSql = xSql & "      ,? AS [店舗CD]  "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "      ,[売上区分CD]  "
    xSql = xSql & "      ,[POS種別]  "
    xSql = xSql & "      ,[外部システム売上コード]  "
    xSql = xSql & " FROM M_売上区分連携 WITH(NOLOCK) "
    xSql = xSql & " WHERE  "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    xSql = xSql & "   AND [POS種別] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCdCopyWith, 8, 0)      '企業CD（コピー元）, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCdCopyWith, 4, 0)      '店舗CD（コピー元）, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosTypeCopyWith, 4, 0)      'POS種別（コピー元）, numeric(4, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkUriageKubunRenkeiCopyWith(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkUriageKubunRenkeiCopyWith = True
    Case Else
        'SQL_NG
        afInsertWorkUriageKubunRenkeiCopyWith = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertWorkNebikiKubunJounalize()
'************************************************************************
'*  関数名      : afInsertWorkNebikiKubunJounalize
'*  機能概要    : 値引区分ワークを登録の振り分け処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdx
    afInsertWorkNebikiKubunJounalize = false 

    If aplngNebikiUsed = 0 Then
        '登録データなし
        afInsertWorkNebikiKubunJounalize = true 
        exit Function
    End If
    
    Call csOutputLogDebug("afInsertWorkNebikiKubunJounalize(tourokuLoad_meisai.asp)", "apstrSetNebikiKubun_UBound:" & UBound(apstrSetNebikiKubun, 2) , agblnDebugMode)

    For xIdx = 0 To UBound(apstrSetNebikiKubun, 2)
        '20以下なら値引区分、そうでなければ値引区分2
        If apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_NEBIKIKUBUNCD, xIdx) <= P_CON_NEBIKIKUBUNCD_MAX Then
            If Not afInsertWorkNebikiKubun(xIdx) Then
                Exit Function
            End If
        Else
            If Not afInsertWorkNebikiKubun2(xIdx) Then
                Exit Function
            End If
        End If
    Next

    If apRequestDataMap.GetLng("idGaibuRenkei", 0) = 2 Then
        For xIdx = 0 To UBound(apstrSetNebikiRenkei, 2)
            If Not afInsertWorkNebikiKubunRenkei(xIdx) Then
                Exit Function
            End If
        Next
    End If
    afInsertWorkNebikiKubunJounalize = true 
End Function

Function afInsertWorkNebikiKubunJounalizeCopyWith()
'************************************************************************
'*  関数名      : afInsertWorkNebikiKubunJounalizeCopyWith
'*  機能概要    : 値引区分ワークを登録の振り分け処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    afInsertWorkNebikiKubunJounalizeCopyWith = false 

    '20以下なら値引区分、そうでなければ値引区分2
    If Not afInsertWorkNebikiKubunCopyWith() Then
        Exit Function
    End If
    If Not afInsertWorkNebikiKubun2CopyWith() Then
        Exit Function
    End If

    '「外部連携有無」については、コピー元があるかどうかの判断で済ませるのでここでは不要
    If Not afInsertWorkNebikiKubunRenkeiCopyWith() Then
        Exit Function
    End If
    afInsertWorkNebikiKubunJounalizeCopyWith = true 
End Function



Function afInsertWorkNebikiKubun(byval vIdx)
'************************************************************************
'*  関数名      : afInsertWorkNebikiKubun
'*  機能概要    : 値引区分ワークを登録
'*  引数        : vIdx：画面表示行数（何行目か、０～）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWorkNebikiKubun = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_値引区分( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD]  "
    xSql = xSql & "      ,[店舗CD]  "
    xSql = xSql & "      ,[値引区分CD]  "
    xSql = xSql & "      ,[値引区分]  "
    xSql = xSql & "      ,[項目名]  "
    xSql = xSql & "      ,[POS区分]  "
    xSql = xSql & "      ,[ﾁｹｯﾄCD]  "
    xSql = xSql & "      ,[優先順位]  "
    xSql = xSql & ") "
    xSql = xSql & "VALUES ("
    xSql = xSql & "   ? " 'SessionID
    Call xParameterList.AddVarchar(apstrSessionId     , 20)
    xSql = xSql & " , ? " '作成日時
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
    xSql = xSql & " , ? " 'サーバ名
    Call xParameterList.AddVarchar(apstrServerName    , 20)
    xSql = xSql & " , ? " '企業CD
    Call xParameterList.AddNumeric(apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_KIGYOCD      , vIdx), 8, 0)
    xSql = xSql & " , ? " '店舗CD
    Call xParameterList.AddNumeric(apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_TENPOCD      , vIdx), 4, 0)
    xSql = xSql & " , ? " '値引区分CD
    Call xParameterList.AddNumeric(apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_NEBIKIKUBUNCD, vIdx), 4, 0)
    xSql = xSql & " , ? " '値引区分
    Call xParameterList.AddNumeric(apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_NEBIKIKUBUN  , vIdx), 1, 0)
    xSql = xSql & " , ? " '項目名
    Call xParameterList.AddVarchar(apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_NAME         , vIdx), 30)
    xSql = xSql & " , ? " 'POS区分
    Call xParameterList.AddNumeric(apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_POSKUBUN     , vIdx), 1, 0)
    xSql = xSql & " , ? " 'ﾁｹｯﾄCD
    Call xParameterList.AddNumeric(apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_TICKETCD     , vIdx), 4, 0)
    xSql = xSql & " , ? " '優先順位
    Call xParameterList.AddNumeric(apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_PRIORITY     , vIdx), 2, 0)
    xSql = xSql & " )" 

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkNebikiKubun(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkNebikiKubun = True
    Case Else
        'SQL_NG
        afInsertWorkNebikiKubun = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWorkNebikiKubun2(byval vIdx)
'************************************************************************
'*  関数名      : afInsertWorkNebikiKubun2
'*  機能概要    : 値引区分2ワークを登録
'*  引数        : vIdx：画面表示行数（何行目か、０～）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWorkNebikiKubun2 = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_値引区分2( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD]  "
    xSql = xSql & "      ,[店舗CD]  "
    xSql = xSql & "      ,[値引区分CD]  "
    xSql = xSql & "      ,[値引区分]  "
    xSql = xSql & "      ,[項目名]  "
    xSql = xSql & "      ,[POS区分]  "
    xSql = xSql & "      ,[ﾁｹｯﾄCD]  "
    xSql = xSql & "      ,[優先順位]  "
    xSql = xSql & ") "
    xSql = xSql & "VALUES ("
    xSql = xSql & "   ? " 'SessionID
    Call xParameterList.AddVarchar(apstrSessionId     , 20)
    xSql = xSql & " , ? " '作成日時
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
    xSql = xSql & " , ? " 'サーバ名
    Call xParameterList.AddVarchar(apstrServerName    , 20)
    xSql = xSql & " , ? " '企業CD
    Call xParameterList.AddNumeric(apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_KIGYOCD      , vIdx), 8, 0)
    xSql = xSql & " , ? " '店舗CD
    Call xParameterList.AddNumeric(apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_TENPOCD      , vIdx), 4, 0)
    xSql = xSql & " , ? " '値引区分CD
    Call xParameterList.AddNumeric(apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_NEBIKIKUBUNCD, vIdx), 4, 0)
    xSql = xSql & " , ? " '値引区分
    Call xParameterList.AddNumeric(apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_NEBIKIKUBUN  , vIdx), 1, 0)
    xSql = xSql & " , ? " '支払項目名
    Call xParameterList.AddVarchar(apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_NAME         , vIdx), 30)
    xSql = xSql & " , ? " 'POS区分
    Call xParameterList.AddNumeric(apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_POSKUBUN     , vIdx), 1, 0)
    xSql = xSql & " , ? " 'ﾁｹｯﾄCD
    Call xParameterList.AddNumeric(apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_TICKETCD     , vIdx), 4, 0)
    xSql = xSql & " , ? " '優先順位
    Call xParameterList.AddNumeric(apstrSetNebikiKubun(P_CON_IDX_NEBIKIKUBUN_PRIORITY     , vIdx), 2, 0)
    xSql = xSql & " )" 

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkNebikiKubun2(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkNebikiKubun2 = True
    Case Else
        'SQL_NG
        afInsertWorkNebikiKubun2 = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWorkNebikiKubunRenkei(byval vIdx)
'************************************************************************
'*  関数名      : afInsertWorkNebikiKubunRenkei
'*  機能概要    : 値引区分ワークを登録
'*  引数        : vIdx：画面表示行数（何行目か、０～）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWorkNebikiKubunRenkei = False
    Call csOutputLogDebug("afInsertWorkNebikiKubunRenkei(tourokuLoad_meisai.asp)", "vIdx = " & vIdx, agblnDebugMode)
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_値引区分連携( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD]  "
    xSql = xSql & "      ,[店舗CD]  "
    xSql = xSql & "      ,[値引区分CD]  "
    xSql = xSql & "      ,[外部システム値引コード]  "
    xSql = xSql & ") "
    xSql = xSql & "VALUES ("
    xSql = xSql & "   ? " 'SessionID
    Call xParameterList.AddVarchar(apstrSessionId     , 20)
    xSql = xSql & " , ? " '作成日時
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
    xSql = xSql & " , ? " 'サーバ名
    Call xParameterList.AddVarchar(apstrServerName    , 20)
    xSql = xSql & " , ? " '企業CD
    Call xParameterList.AddNumeric(apstrSetNebikiRenkei(P_CON_IDX_NEBIKIRENKEI_KIGYOCD      , vIdx), 8, 0)
    xSql = xSql & " , ? " '店舗CD
    Call xParameterList.AddNumeric(apstrSetNebikiRenkei(P_CON_IDX_NEBIKIRENKEI_TENPOCD      , vIdx), 4, 0)
    xSql = xSql & " , ? " '値引区分CD
    Call xParameterList.AddNumeric(apstrSetNebikiRenkei(P_CON_IDX_NEBIKIRENKEI_NEBIKIKUBUNCD, vIdx), 4, 0)
    xSql = xSql & " , ? " '外部システム値引コード
    Call xParameterList.AddVarchar(apstrSetNebikiRenkei(P_CON_IDX_NEBIKIRENKEI_GAIBUCD      , vIdx), 20)
    xSql = xSql & " )" 

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkNebikiKubunRenkei(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkNebikiKubunRenkei = True
    Case Else
        'SQL_NG
        afInsertWorkNebikiKubunRenkei = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertWorkNebikiKubunCopyWith()
'************************************************************************
'*  関数名      : afInsertWorkNebikiKubunCopyWith
'*  機能概要    : 値引区分ワークを登録
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWorkNebikiKubunCopyWith = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_値引区分( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD]  "
    xSql = xSql & "      ,[店舗CD]  "
    xSql = xSql & "      ,[値引区分CD]  "
    xSql = xSql & "      ,[値引区分]  "
    xSql = xSql & "      ,[項目名]  "
    xSql = xSql & "      ,[POS区分]  "
    xSql = xSql & "      ,[ﾁｹｯﾄCD]  "
    xSql = xSql & "      ,[優先順位]  "
    xSql = xSql & ") "
    xSql = xSql & " SELECT "
    xSql = xSql & "       ? AS [SessionID] "
    xSql = xSql & "      ,? AS [作成日時] "
    xSql = xSql & "      ,? AS [サーバー名] "
    xSql = xSql & "      ,? AS [企業CD]  "
    xSql = xSql & "      ,? AS [店舗CD]  "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "      ,[値引区分CD]  "
    xSql = xSql & "      ,[値引区分]  "
    xSql = xSql & "      ,[項目名]  "
    xSql = xSql & "      ,[POS区分]  "
    xSql = xSql & "      ,[ﾁｹｯﾄCD]  "
    xSql = xSql & "      ,[優先順位]  "
    xSql = xSql & " FROM M_値引区分 WITH(NOLOCK) "
    xSql = xSql & " WHERE  "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCdCopyWith, 8, 0)      '企業CD（コピー元）, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCdCopyWith, 4, 0)      '店舗CD（コピー元）, numeric(4, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkNebikiKubunCopyWith(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkNebikiKubunCopyWith = True
    Case Else
        'SQL_NG
        afInsertWorkNebikiKubunCopyWith = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWorkNebikiKubun2CopyWith()
'************************************************************************
'*  関数名      : afInsertWorkNebikiKubun2CopyWith
'*  機能概要    : 値引区分2ワークを登録
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWorkNebikiKubun2CopyWith = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_値引区分2( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD]  "
    xSql = xSql & "      ,[店舗CD]  "
    xSql = xSql & "      ,[値引区分CD]  "
    xSql = xSql & "      ,[値引区分]  "
    xSql = xSql & "      ,[項目名]  "
    xSql = xSql & "      ,[POS区分]  "
    xSql = xSql & "      ,[ﾁｹｯﾄCD]  "
    xSql = xSql & "      ,[優先順位]  "
    xSql = xSql & ") "
    xSql = xSql & " SELECT "
    xSql = xSql & "       ? AS [SessionID] "
    xSql = xSql & "      ,? AS [作成日時] "
    xSql = xSql & "      ,? AS [サーバー名] "
    xSql = xSql & "      ,? AS [企業CD]  "
    xSql = xSql & "      ,? AS [店舗CD]  "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "      ,[値引区分CD]  "
    xSql = xSql & "      ,[値引区分]  "
    xSql = xSql & "      ,[項目名]  "
    xSql = xSql & "      ,[POS区分]  "
    xSql = xSql & "      ,[ﾁｹｯﾄCD]  "
    xSql = xSql & "      ,[優先順位]  "
    xSql = xSql & " FROM M_値引区分2 WITH(NOLOCK) "
    xSql = xSql & " WHERE  "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCdCopyWith, 8, 0)      '企業CD（コピー元）, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCdCopyWith, 4, 0)      '店舗CD（コピー元）, numeric(4, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkNebikiKubun2CopyWith(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkNebikiKubun2CopyWith = True
    Case Else
        'SQL_NG
        afInsertWorkNebikiKubun2CopyWith = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWorkNebikiKubunRenkeiCopyWith()
'************************************************************************
'*  関数名      : afInsertWorkNebikiKubunRenkeiCopyWith
'*  機能概要    : 値引区分ワークを登録
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWorkNebikiKubunRenkeiCopyWith = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_値引区分連携( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD]  "
    xSql = xSql & "      ,[店舗CD]  "
    xSql = xSql & "      ,[値引区分CD]  "
    xSql = xSql & "      ,[外部システム値引コード]  "
    xSql = xSql & ") "
    xSql = xSql & " SELECT "
    xSql = xSql & "       ? AS [SessionID] "
    xSql = xSql & "      ,? AS [作成日時] "
    xSql = xSql & "      ,? AS [サーバー名] "
    xSql = xSql & "      ,? AS [企業CD]  "
    xSql = xSql & "      ,? AS [店舗CD]  "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "      ,[値引区分CD]  "
    xSql = xSql & "      ,[外部システム値引コード]  "
    xSql = xSql & " FROM M_値引区分連携 WITH(NOLOCK) "
    xSql = xSql & " WHERE  "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddNumeric(aplngKigyoCdCopyWith, 8, 0)      '企業CD（コピー元）, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCdCopyWith, 4, 0)      '店舗CD（コピー元）, numeric(4, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkNebikiKubunRenkeiCopyWith(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkNebikiKubunRenkeiCopyWith = True
    Case Else
        'SQL_NG
        afInsertWorkNebikiKubunRenkeiCopyWith = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWorkTaxTypeJounalize()
'************************************************************************
'*  関数名      : afInsertWorkTaxTypeJounalize
'*  機能概要    : 税種類ワークを登録の振り分け処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xIdx
    afInsertWorkTaxTypeJounalize = false 
    
    Call csOutputLogDebug("afInsertWorkTaxTypeJounalize(tourokuLoad_meisai.asp)", "apstrSetTaxType_UBound:" & UBound(apstrSetTaxType, 2) , agblnDebugMode)
    
    If apstrSetTaxType(P_CON_IDX_TAX_TYPE_SET_FLAG, 0) = P_CON_TAX_TYPE_SET Then
        '税種類を設定する場合のみ
        For xIdx = 0 To UBound(apstrSetTaxType, 2)
            If Not afInsertWorkTaxType(xIdx) Then
                Exit Function
            End If
        Next
    End If
    '付加情報の更新
    If Not afUpdateWorkFuka_TaxType() Then
        Exit Function
    End If

    afInsertWorkTaxTypeJounalize = true 
End Function

Function afInsertWorkTaxTypeJounalizeCopyWith()
'************************************************************************
'*  関数名      : afInsertWorkTaxTypeJounalizeCopyWith
'*  機能概要    : 税種類ワークを登録の振り分け処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************

    afInsertWorkTaxTypeJounalizeCopyWith = false 

    If Not afInsertWorkTaxTypeCopyWith() Then
        Exit Function
    End If

    afInsertWorkTaxTypeJounalizeCopyWith = true 
End Function

Function afInsertWorkTaxType_FromMaster(byval vKigyoCd, byval vTenpoCd, byval vPosType)
'************************************************************************
'*  関数名      : afInsertWorkTaxType_FromMaster
'*  機能概要    : 検索結果をワークテーブルに登録
'*  引数        : vKigyoCd：作成対象の企業CD
'*              : vTenpoCd：作成対象の店舗CD
'*              : vPosType：作成対象のPOS種別
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWorkTaxType_FromMaster = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " INSERT INTO WM_売上ﾃﾞｰﾀ取込_税種類設定 ("
    xSql = xSql & "   作成日時"
    xSql = xSql & "   , AspitID"
    xSql = xSql & "   , SESSIONID"
    xSql = xSql & "   , サーバー名"
    xSql = xSql & "   , 企業CD"
    xSql = xSql & "   , 店舗CD"
    xSql = xSql & "   , POS種別"
    xSql = xSql & "   , 税種類CD"
    xSql = xSql & "   , 税種類名称"
    xSql = xSql & "   , 消費税区分"
    xSql = xSql & "   , 消費税率区分"
    xSql = xSql & "   , 新消費税区分"
    xSql = xSql & "   , 新消費税率区分"
    xSql = xSql & " )"
    xSql = xSql & " SELECT"
    xSql = xSql & "   ? AS 作成日時"
    xSql = xSql & "   , ? AS AspitID"
    xSql = xSql & "   , ? AS SESSIONID"
    xSql = xSql & "   , ? AS サーバー名"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)        'AspitID, varchar(60)
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & "   , 企業CD"
    xSql = xSql & "   , ? AS 店舗CD"
    Call xParameterList.AddNumeric(vTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)、店舗CDは「全店設定」の場合はねじ変えるため引き継ぎ店舗CD
    xSql = xSql & "   , POS種別"
    xSql = xSql & "   , 税種類CD"
    xSql = xSql & "   , 税種類名称"
    xSql = xSql & "   , 消費税区分"
    xSql = xSql & "   , 消費税率区分"
    xSql = xSql & "   , 新消費税区分"
    xSql = xSql & "   , 新消費税率区分"
    xSql = xSql & " FROM M_売上ﾃﾞｰﾀ取込_税種類設定 WITH(NOLOCK)"
    xSql = xSql & " WHERE"
    xSql = xSql & "   企業CD = ?"
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    xSql = xSql & "   AND POS種別 = ?"
    Call xParameterList.AddNumeric(vPosType, 2, 0)      'POS種別, numeric(2, 0)
    xSql = xSql & "   AND ("
    xSql = xSql & "     店舗CD = ?"
    Call xParameterList.AddNumeric(vTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "     OR ("
    xSql = xSql & "       店舗CD = 0"
    xSql = xSql & "       AND NOT EXISTS ("
    xSql = xSql & "         SELECT *" 
    xSql = xSql & "         FROM M_売上ﾃﾞｰﾀ取込_税種類設定 WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(vKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    xSql = xSql & "         AND 店舗CD = ?"
    Call xParameterList.AddNumeric(vTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "         AND POS種別 = ?"
    Call xParameterList.AddNumeric(vPosType, 2, 0)      'POS種別, numeric(2, 0)
    xSql = xSql & "       )"
    xSql = xSql & "     )"
    xSql = xSql & "   )"
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkTaxType_FromMaster(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkTaxType_FromMaster = True
    Case Else
        'SQL_NG
        afInsertWorkTaxType_FromMaster = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWorkTaxType(byval vIdx)
'************************************************************************
'*  関数名      : afInsertWorkTaxType
'*  機能概要    : 税種類ワークを登録
'*  引数        : vIdx：画面表示行数（何行目か、０～）
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWorkTaxType = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO WM_売上ﾃﾞｰﾀ取込_税種類設定( "
    xSql = xSql & "       [作成日時] "
    xSql = xSql & "      ,[AspitID] "
    xSql = xSql & "      ,[SESSIONID] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD]  "
    xSql = xSql & "      ,[店舗CD]  "
    xSql = xSql & "      ,[POS種別]  "
    xSql = xSql & "      ,[税種類CD]  "
    xSql = xSql & "      ,[税種類名称]  "
    xSql = xSql & "      ,[消費税区分]  "
    xSql = xSql & "      ,[消費税率区分]  "
    xSql = xSql & "      ,[新消費税区分]  "
    xSql = xSql & "      ,[新消費税率区分]  "
    xSql = xSql & ") "
    xSql = xSql & "VALUES ("
    xSql = xSql & "   ? " '作成日時
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    xSql = xSql & " , ? " 'AspitID
    Call xParameterList.AddVarchar(apstrAspitID, 60)        'AspitID, varchar(60)
    xSql = xSql & " , ? " 'SESSIONID
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    xSql = xSql & " , ? " 'サーバー名
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    xSql = xSql & " , ? " '企業CD
    Call xParameterList.AddNumeric(apstrSetTaxType(P_CON_IDX_TAX_TYPE_KIGYO_CD          , vIdx), 8, 0)
    xSql = xSql & " , ? " '店舗CD
    Call xParameterList.AddNumeric(apstrSetTaxType(P_CON_IDX_TAX_TYPE_TENPO_CD          , vIdx), 4, 0)
    xSql = xSql & " , ? " 'POS種別
    Call xParameterList.AddNumeric(apstrSetTaxType(P_CON_IDX_TAX_TYPE_POS_TYPE, vIdx)   , 2, 0)
    xSql = xSql & " , ? " '税種類CD
    Call xParameterList.AddNumeric(apstrSetTaxType(P_CON_IDX_TAX_TYPE_TAX_TYPE_CD       , vIdx), 2, 0)
    xSql = xSql & " , ? " '税種類名称
    Call xParameterList.AddVarchar(apstrSetTaxType(P_CON_IDX_TAX_TYPE_TAX_TYPE_NAME     , vIdx), 20)
    xSql = xSql & " , ? " '消費税区分
    Call xParameterList.AddNumeric(apstrSetTaxType(P_CON_IDX_TAX_TYPE_TAX_KUBUN         , vIdx), 1, 0)
    xSql = xSql & " , ? " '消費税率区分
    Call xParameterList.AddNumeric(apstrSetTaxType(P_CON_IDX_TAX_TYPE_TAX_RATE_KUBUN    , vIdx), 1, 0)
    xSql = xSql & " , ? " '新消費税区分
    Call xParameterList.AddNumeric(apstrSetTaxType(P_CON_IDX_TAX_TYPE_TAX_KUBUN_NEW     , vIdx), 1, 0)
    xSql = xSql & " , ? " '新消費税率区分
    Call xParameterList.AddNumeric(apstrSetTaxType(P_CON_IDX_TAX_TYPE_TAX_RATE_KUBUN_NEW, vIdx), 1, 0)
    xSql = xSql & " )" 

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkTaxType(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkTaxType = True
    Case Else
        'SQL_NG
        afInsertWorkTaxType = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afUpdateWorkFuka_TaxType()
'************************************************************************
'*  関数名      : afUpdateWorkFuka_TaxType
'*  機能概要    : WM_売上ﾃﾞｰﾀ取込管理_付加情報を更新
'*  引数        : 
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afUpdateWorkFuka_TaxType = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " UPDATE WM_売上ﾃﾞｰﾀ取込管理_付加情報 SET"
    xSql = xSql & " 税種類設定ﾌﾗｸﾞ = ?"
    xSql = xSql & " , 新税種類開始日 = ?"
    xSql = xSql & " WHERE 作成日時 = ?"
    xSql = xSql & " AND SESSIONID = ?"
    xSql = xSql & " AND サーバー名 = ?"
    xSql = xSql & " AND 企業CD = ?"
    xSql = xSql & " AND 店舗CD = ?"
    xSql = xSql & " AND POS種別 = ?"

    '税種類設定ﾌﾗｸﾞ
    Call xParameterList.AddNumeric(apstrSetTaxType(P_CON_IDX_TAX_TYPE_SET_FLAG, 0), 1, 0)
    '新税種類開始日
    Call xParameterList.AddVarchar(apstrSetTaxType(P_CON_IDX_TAX_TYPE_NEW_TAX_TYPE_START_DATE, 0), 20)
    '作成日時
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
    'SessionID
    Call xParameterList.AddVarchar(apstrSessionId, 20)
    'サーバ名
    Call xParameterList.AddVarchar(apstrServerName, 20)
    '企業CD
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)
    '店舗CD
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)
    'POS種別
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afUpdateWorkFuka_TaxType(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afUpdateWorkFuka_TaxType = True
    Case Else
        'SQL_NG
        afUpdateWorkFuka_TaxType = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertWorkTaxTypeCopyWith()
'************************************************************************
'*  関数名      : afInsertWorkTaxTypeCopyWith
'*  機能概要    : 税種類ワークを登録
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.4.13  【保守】No.136 売上データ取込設定画面にてエラーが発生する件について by 松尾
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertWorkTaxTypeCopyWith = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " INSERT INTO WM_売上ﾃﾞｰﾀ取込_税種類設定 ("
    xSql = xSql & "   作成日時"
    xSql = xSql & "   , AspitID"
    xSql = xSql & "   , SESSIONID"
    xSql = xSql & "   , サーバー名"
    xSql = xSql & "   , 企業CD"
    xSql = xSql & "   , 店舗CD"
    xSql = xSql & "   , POS種別"
    xSql = xSql & "   , 税種類CD"
    xSql = xSql & "   , 税種類名称"
    xSql = xSql & "   , 消費税区分"
    xSql = xSql & "   , 消費税率区分"
    xSql = xSql & "   , 新消費税区分"
    xSql = xSql & "   , 新消費税率区分"
    xSql = xSql & " )"
    xSql = xSql & " SELECT"
    xSql = xSql & "   ? AS 作成日時"
    xSql = xSql & "   , ? AS AspitID"
    xSql = xSql & "   , ? AS SESSIONID"
    xSql = xSql & "   , ? AS サーバー名"
    xSql = xSql & "   , ? AS 企業CD"
    xSql = xSql & "   , ? AS 店舗CD"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)        'AspitID, varchar(60)
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバー名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "   , POS種別"
    xSql = xSql & "   , 税種類CD"
    xSql = xSql & "   , 税種類名称"
    xSql = xSql & "   , 消費税区分"
    xSql = xSql & "   , 消費税率区分"
    xSql = xSql & "   , 新消費税区分"
    xSql = xSql & "   , 新消費税率区分"
    xSql = xSql & " FROM M_売上ﾃﾞｰﾀ取込_税種類設定 WITH(NOLOCK)"
    xSql = xSql & " WHERE"
    xSql = xSql & "   企業CD = ?"
    Call xParameterList.AddNumeric(aplngKigyoCdCopyWith, 8, 0)      '企業CD（コピー元）, numeric(8, 0)
    xSql = xSql & "   AND POS種別 = ?"
    Call xParameterList.AddNumeric(aplngPosTypeCopyWith, 2, 0)      'POS種別, numeric(2, 0)
    xSql = xSql & "   AND ("
    xSql = xSql & "     店舗CD = ?"
    Call xParameterList.AddNumeric(aplngTenpoCdCopyWith, 4, 0)      '店舗CD（コピー元）, numeric(4, 0)
    xSql = xSql & "     OR ("
    xSql = xSql & "       店舗CD = 0"
    xSql = xSql & "       AND NOT EXISTS ("
    xSql = xSql & "         SELECT *" 
    xSql = xSql & "         FROM M_売上ﾃﾞｰﾀ取込_税種類設定 WITH(NOLOCK)"
    xSql = xSql & "         WHERE 企業CD = ?"
    Call xParameterList.AddNumeric(aplngKigyoCdCopyWith, 8, 0)      '企業CD（コピー元）, numeric(8, 0)
    xSql = xSql & "         AND 店舗CD = ?"
    Call xParameterList.AddNumeric(aplngTenpoCdCopyWith, 4, 0)      '店舗CD（コピー元）, numeric(4, 0)
    xSql = xSql & "         AND POS種別 = ?"
    Call xParameterList.AddNumeric(aplngPosTypeCopyWith, 2, 0)      'POS種別, numeric(2, 0)
    xSql = xSql & "       )"
    xSql = xSql & "     )"
    xSql = xSql & "   )"

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkTaxTypeCopyWith(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkTaxTypeCopyWith = True
    Case Else
        'SQL_NG
        afInsertWorkTaxTypeCopyWith = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetWorkDataList()
'************************************************************************
'*  関数名      : afGetWorkDataList
'*  機能概要    : 明細表示用データを取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 【修正POINT：実績項目追加】
'*                【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    
    afGetWorkDataList = False
    
    Set xParameterList = New ParameterList
    'SQL文(件数取得)

    xSql = ""
    xSql = xSql & "SELECT"
    xSql = xSql & " COUNT(*) AS 件数"
    xSql = xSql & " FROM [WM_売上ﾃﾞｰﾀ取込管理_付加情報] TBL_付加 WITH(NOLOCK) "
    xSql = xSql & "   LEFT JOIN [WM_売上ﾃﾞｰﾀ取込管理] TBL_管理 WITH(NOLOCK) "
    xSql = xSql & "   ON   TBL_付加.SessionID = TBL_管理.SessionID "
    xSql = xSql & "   AND  TBL_付加.作成日時 = TBL_管理.作成日時 "
    xSql = xSql & "   AND  TBL_付加.サーバー名 = TBL_管理.サーバー名 "
    xSql = xSql & "   AND  TBL_付加.企業CD = TBL_管理.企業CD "
    xSql = xSql & " WHERE"
    xSql = xSql & "   TBL_付加.[SESSIONID] = ? "
    xSql = xSql & "   AND TBL_付加.[作成日時] = ? "
    xSql = xSql & "   AND TBL_付加.[サーバー名] = ? "
    xSql = xSql & "   AND TBL_付加.[企業CD] = ? "
    xSql = xSql & "   AND TBL_付加.[店舗CD] = ? "
    xSql = xSql & "   AND TBL_付加.[POS種別] = ? "
    xSql = xSql & "   AND TBL_管理.[店舗CD] IN (0, ?) "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)

    Set xDBResult = cfSelectFirstData(xSql, xParameterList, "afGetWorkDataList(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        aplngDataCount = CLng(xDBResult.FirstData)
    Case Else
        'SQL_NG & SQL_DATA_NONE
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    xParameterList.Clear()

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT TOP 1"
    '----「基本情報」として共通部に出すもの----
    xSql = xSql & "   TBL_付加.[SessionID]"
    xSql = xSql & "   , TBL_付加.[作成日時]"
    xSql = xSql & "   , TBL_付加.[サーバー名]"
    xSql = xSql & "   , TBL_付加.[企業CD]"
    xSql = xSql & "   , TBL_付加.[店舗CD]"
    xSql = xSql & "   , TBL_付加.[POS種別]"
    xSql = xSql & "   , TBL_付加.[ﾒｰｶｰCD]"
    xSql = xSql & "   , TBL_付加.[POS機種名]"
    xSql = xSql & "   , TBL_付加.[経路CD]"
    xSql = xSql & "   , M_企業.[企業名称]"
    xSql = xSql & "   , M_店舗.[店舗名称]"
    xSql = xSql & "   , TBL_FMT.[ﾌｫｰﾏｯﾄ名称]"
    xSql = xSql & "   , TBL_ﾒｰｶｰ.[ﾒｰｶｰ名称]"
    xSql = xSql & "   , TBL_経路.[経路名称] "

    '----「売上ﾃﾞｰﾀ取込管理」を中心に、各画面固有に出すもの----
    xSql = xSql & "  , ISNULL(TBL_管理.[企業CD], 0)                      AS 管理_企業CD "
    xSql = xSql & "  , ISNULL(TBL_管理.[店舗CD], 0)                      AS 管理_店舗CD "
    xSql = xSql & "  , ISNULL(TBL_管理.[POS種別], 0)                     AS 管理_POS種別 "
    xSql = xSql & "  , ISNULL(TBL_管理.[端末番号], '')                   AS 管理_端末番号 "
    xSql = xSql & "  , TBL_管理.[POS企業CD]                              AS 管理_POS企業CD "
    xSql = xSql & "  , ISNULL(TBL_管理.[値引区分ﾏｽﾀ取込ﾌﾗｸﾞ], 0)         AS 管理_値引区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[売上区分ﾏｽﾀ取込ﾌﾗｸﾞ], 0)         AS 管理_売上区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ], 0)             AS 管理_ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ], 0)         AS 管理_ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層ﾏｽﾀ取込ﾌﾗｸﾞ], 0)             AS 管理_客層ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ], 0)       AS 管理_ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰ別税ﾌﾗｸﾞ], 0)                AS 管理_ﾒﾆｭｰ別税ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ], 0)          AS 管理_ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別税抜ﾌﾗｸﾞ], 0)              AS 管理_時間別税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別単品値引ﾌﾗｸﾞ], 0)          AS 管理_時間別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別席料ﾌﾗｸﾞ], 0)              AS 管理_時間別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ], 0)           AS 管理_時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別値引ﾌﾗｸﾞ], 0)              AS 管理_時間別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層別税ﾌﾗｸﾞ], 0)                AS 管理_客層別税ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層別単品値引ﾌﾗｸﾞ], 0)          AS 管理_客層別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層別席料ﾌﾗｸﾞ], 0)              AS 管理_客層別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ], 0)           AS 管理_客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層別値引ﾌﾗｸﾞ], 0)              AS 管理_客層別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾁｹｯﾄ税抜ﾌﾗｸﾞ], 0)                AS 管理_ﾁｹｯﾄ税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[個別取込ﾌﾗｸﾞ], 0)                AS 管理_個別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[個別企業受信ﾊﾟｽ], '')            AS 管理_個別企業受信ﾊﾟｽ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾃﾝﾎﾟｽﾌﾗｸﾞ], 0)                   AS 管理_ﾃﾝﾎﾟｽﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[NECACT部門使用区分], 0)          AS 管理_NECACT部門使用区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ], 0)          AS 管理_時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[INOUT取込ﾌﾗｸﾞ], 0)               AS 管理_INOUT取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD], '')             AS 管理_ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD], '')         AS 管理_ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称], '')       AS 管理_ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称 "
    xSql = xSql & "  , ISNULL(TBL_管理.[営業日合算ﾌﾗｸﾞ], 0)              AS 管理_営業日合算ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[店舗ﾒﾆｭｰ取込方法], 0)            AS 管理_店舗ﾒﾆｭｰ取込方法 "
    xSql = xSql & "  , ISNULL(TBL_管理.[個別結果送信ﾒｰﾙｱﾄﾞﾚｽ], '')       AS 管理_個別結果送信ﾒｰﾙｱﾄﾞﾚｽ "
    xSql = xSql & "  , ISNULL(TBL_管理.[上書ﾌﾗｸﾞ], 0)                    AS 管理_上書ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ], 0)             AS 管理_ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[NEC合計値引401取込ﾌﾗｸﾞ], 0)      AS 管理_NEC合計値引401取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別取込ﾌﾗｸﾞ], 0)              AS 管理_時間別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰ別取込ﾌﾗｸﾞ], 0)              AS 管理_ﾒﾆｭｰ別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[客層別取込ﾌﾗｸﾞ], 0)              AS 管理_客層別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[券売機設置台数], 0)              AS 管理_券売機設置台数 "
    xSql = xSql & "  , ISNULL(TBL_管理.[営業開始時刻], '')               AS 管理_営業開始時刻 "
    xSql = xSql & "  , ISNULL(TBL_管理.[営業時刻区分], 0)                AS 管理_営業時刻区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰCD取得元区分], 0)            AS 管理_ﾒﾆｭｰCD取得元区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[ｻｰﾊﾞ優先ﾌﾗｸﾞ], 0)                AS 管理_ｻｰﾊﾞ優先ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[時間別客層取込ﾌﾗｸﾞ], 0)          AS 管理_時間別客層取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[支払明細取込ﾌﾗｸﾞ], 0)            AS 管理_支払明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[値引明細取込ﾌﾗｸﾞ], 0)            AS 管理_値引明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾁｹｯﾄ売上取込ﾌﾗｸﾞ], 0)            AS 管理_ﾁｹｯﾄ売上取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ], 0)          AS 管理_ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[取消明細取込ﾌﾗｸﾞ], 0)            AS 管理_取消明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[売上速報取込ﾌﾗｸﾞ], 0)            AS 管理_売上速報取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[TECﾌﾘｰ1集計区分], 0)             AS 管理_TECﾌﾘｰ1集計区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[TECﾌﾘｰ2集計区分], 0)             AS 管理_TECﾌﾘｰ2集計区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[TECﾌﾘｰ3集計区分], 0)             AS 管理_TECﾌﾘｰ3集計区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[TECﾒﾆｭｰ別ﾌﾘｰ集計区分], 0)        AS 管理_TECﾒﾆｭｰ別ﾌﾘｰ集計区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[TEC売上税抜計算], 0)             AS 管理_TEC売上税抜計算 "
    xSql = xSql & "  , ISNULL(TBL_管理.[TEC売上税抜計算端数処理区分], 1) AS 管理_TEC売上税抜計算端数処理区分 "
    xSql = xSql & "  , ISNULL(TBL_管理.[poscube軽減税率対応ﾌﾗｸﾞ], 0)     AS 管理_poscube軽減税率対応ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[項目説明], '')                   AS 管理_項目説明 "
    xSql = xSql & "  , ISNULL(TBL_付加.[集信終了日], '')                 AS 付加_集信終了日 "
    xSql = xSql & "  , ISNULL(TBL_付加.[店舗説明], '')                   AS 付加_店舗説明 "
    xSql = xSql & "  , ISNULL(TBL_管理.[消費税端数処理], 0)              AS 変換_消費税端数処理区分 "
    xSql = xSql & "  , ISNULL(TBL_付加.[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系], 0)       AS 付加_ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系 "
    xSql = xSql & "  , ISNULL(TBL_付加.[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称], 0)       AS 付加_ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称 "
    xSql = xSql & "  , ISNULL(TBL_付加.[ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価], 0)           AS 付加_ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価 "
    xSql = xSql & "  , ISNULL(TBL_付加.[税種類設定ﾌﾗｸﾞ], 0)              AS 付加_税種類設定ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_付加.[新税種類開始日], '9999/99/99')   AS 付加_新税種類開始日 "
    xSql = xSql & "  , ISNULL(TBL_管理.[売上日判断基準日時], 0)          AS 管理_売上日判断基準日時 "
    xSql = xSql & "  , ISNULL(TBL_管理.[売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ], 0)         AS 管理_売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ], 0)       AS 管理_ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ISNULL(TBL_管理.[日報単品値割引ﾌﾗｸﾞ], 0)          AS 管理_日報単品値割引ﾌﾗｸﾞ "

    xSql = xSql & " FROM [WM_売上ﾃﾞｰﾀ取込管理_付加情報] TBL_付加 WITH(NOLOCK) "
    xSql = xSql & "   LEFT JOIN [WM_売上ﾃﾞｰﾀ取込管理] TBL_管理 WITH(NOLOCK) "
    xSql = xSql & "   ON   TBL_付加.SessionID = TBL_管理.SessionID "
    xSql = xSql & "   AND  TBL_付加.作成日時 = TBL_管理.作成日時 "
    xSql = xSql & "   AND  TBL_付加.サーバー名 = TBL_管理.サーバー名 "
    xSql = xSql & "   AND  TBL_付加.企業CD = TBL_管理.企業CD "
    xSql = xSql & "   LEFT JOIN M_企業 WITH(NOLOCK) "
    xSql = xSql & "     ON TBL_付加.企業CD = M_企業.企業CD "
    xSql = xSql & "   LEFT JOIN M_店舗 WITH(NOLOCK) "
    xSql = xSql & "     ON TBL_付加.企業CD = M_店舗.企業CD "
    xSql = xSql & "     AND TBL_付加.店舗CD = M_店舗.店舗CD "
    xSql = xSql & "   LEFT JOIN MNT_売上ﾃﾞｰﾀ取込ﾌｫｰﾏｯﾄ TBL_FMT WITH(NOLOCK) "
    xSql = xSql & "     ON TBL_付加.POS種別 = TBL_FMT.POS種別 "
    xSql = xSql & "   LEFT JOIN MNT_売上ﾃﾞｰﾀ取込POSﾒｰｶｰ TBL_ﾒｰｶｰ WITH(NOLOCK) "
    xSql = xSql & "     ON TBL_付加.ﾒｰｶｰCD = TBL_ﾒｰｶｰ.ﾒｰｶｰCD "
    xSql = xSql & "   LEFT JOIN MNT_売上ﾃﾞｰﾀ取込集信経路 TBL_経路 WITH(NOLOCK) "
    xSql = xSql & "     ON TBL_付加.経路CD = TBL_経路.経路CD "
    xSql = xSql & " WHERE"
    xSql = xSql & "   TBL_付加.[SESSIONID] = ? "
    xSql = xSql & "   AND TBL_付加.[作成日時] = ? "
    xSql = xSql & "   AND TBL_付加.[サーバー名] = ? "
    xSql = xSql & "   AND TBL_付加.[企業CD] = ? "
    xSql = xSql & "   AND TBL_付加.[店舗CD] = ? "
    xSql = xSql & "   AND TBL_付加.[POS種別] = ? "
    xSql = xSql & "   AND TBL_管理.[店舗CD] IN (0, ?) "
    xSql = xSql & " ORDER BY"
    xSql = xSql & "   TBL_管理.店舗CD DESC"                                 '自企業がある場合は、自企業をとってくるため、DESC

    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    Set apMeisaiDBResult = cfSelectArrayData(xSql, xParameterList, "afGetWorkDataList(tourokuLoad_meisai.asp)")
    Select Case apMeisaiDBResult.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apMeisaiDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetWorkDataList = True
    
End Function

Sub asMakeBaseInformation()
'************************************************************************
'*  関数名      : asMakeBaseInformation()
'*  機能概要    : 選択した「POS種別」に対する基本情報を取得
'*  引数        : 無し
'*  備考        : 取得内容は以下
'*                経路CD、ﾒｰｶｰCD、
'*                次に表示する画面、登録画面の最大数、今現在の画面数（先頭から）、最終画面か否か
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************

    Const X_CON_IDX_GAMEN_USE_SABUN = 1   'SQLの都合による「画面番号」と「IDX（SELECTで出てくる順番）」のズレ
    Const X_CON_IDX_GAMEN_SOUSU     = 8   '使用可不可にかかわらない、登録画面の総数（8）
    
    Dim xIdx
    Dim xStepCount
    

    '経路など、選択情報をもとに必要な情報をセット
    If aplngDataCount > 0 Then
        aplngMakerCd    = cLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_MAKERCD, 0))
        apstrMakerName  = apMeisaiDBResult.RecordTbl(P_CON_IDX_MAKERNAME, 0)
        apstrFormatName = apMeisaiDBResult.RecordTbl(P_CON_IDX_FORMATNAME, 0)
        aplngKeiroCd    = cLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_KEIROCD, 0))
        apstrKeiroName  = apMeisaiDBResult.RecordTbl(P_CON_IDX_KEIRONAME, 0)

        '店舗名は全店設定があるのでそのねじ替え（企業選択ありかつ店舗「0」の場合を全店設定とする）
        If cLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_TENPOCD, 0)) = 0 And cLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_KIGYOCD, 0)) <> 0 Then
            apMeisaiDBResult.RecordTbl(P_CON_IDX_TENPONAME, 0) = P_CON_ZENTEN_NAME
        End If
    Else
        aplngMakerCd    = 0
        apstrFormatName = ""
        apstrPosName    = ""
        aplngKeiroCd    = 0
        apstrKeiroName  = ""
    End If
    Call csOutputLogDebug("asMakeBaseInformation(tourokuLoad_meisai.asp)", "aplngMakerCd：" & aplngMakerCd, agblnDebugMode)
    Call csOutputLogDebug("asMakeBaseInformation(tourokuLoad_meisai.asp)", "apstrPosName：" & apstrPosName, agblnDebugMode)
    Call csOutputLogDebug("asMakeBaseInformation(tourokuLoad_meisai.asp)", "aplngKeiroCd：" & aplngKeiroCd, agblnDebugMode)

    '画面使用可不可設定
    '画面番号と合わせるため、「IDX＝0」のエリアは使わない（１～を使用する）
    aplngGamenUseFullCount = 1
    If apPosTypeInformation.RecordCnt = 0 Then
        '新規画面（最初の画面）は必ず使う
        aplngGamenUsable(1) = 0
    Else
        For xIdx = 2 To P_CON_GAMEN_NO_MAX
            '未使用の画面　※画面２（IDXも2）の場合は、コピー無しの場合も「使用なし」扱い
            If cLng(apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_GAMEN1 - 1 + xIdx, 0)) = 0 Or _
                (xIdx = P_CON_GAMEN_NO_2 And aplngCopyWithMode = 0) Then
                aplngGamenUsable(xIdx) = 0  '0：使用不可
                
            '全店準拠の場合は、２～６の画面は使用しない
            ElseIf ( (xIdx > P_CON_GAMEN_NO_1) And (xIdx < P_CON_GAMEN_NO_7) ) And aplngFollowZenten = 1  Then
                aplngGamenUsable(xIdx) = 0  '0：使用不可
            Else
                aplngGamenUsable(xIdx) = 1  '1：使用可
                aplngGamenUseFullCount = aplngGamenUseFullCount + 1
            End If
            Call csOutputLogDebug("asMakeBaseInformation(tourokuLoad_meisai.asp)", "xIdx：" & xIdx, agblnDebugMode)
            Call csOutputLogDebug("asMakeBaseInformation(tourokuLoad_meisai.asp)", "aplngGamenUsable(xIdx)：" & aplngGamenUsable(xIdx), agblnDebugMode)
            
        Next
    End If

    '次に表示する画面決定
    if aplngPrevNextMode = 1 Then
        '前へボタン
        xStepCount = - 1
        Call csOutputLogDebug("asMakeBaseInformation(tourokuLoad_meisai.asp)", "xStepCount：" & xStepCount, agblnDebugMode)
        
        '元画面「3」の場合、画面使用可不可のIDXは「3」なので、スタート（1つ前の画面）のIDXは「元画面番号-1」、そこから「1」まで1つずつデクリメント
        For xIdx = aplngSourceGamenNo - 1 To 1 Step xStepCount
            Call csOutputLogDebug("asMakeBaseInformation(tourokuLoad_meisai.asp)", "前の画面[" & (xIdx) & "]使用有無：" & aplngGamenUsable(xIdx), agblnDebugMode)
            if aplngGamenUsable(xIdx) = "1" then
                aplngNextGamenNo = xIdx
                Call csOutputLogDebug("asMakeBaseInformation(tourokuLoad_meisai.asp)", "aplngNextGamenNo決定 = " & aplngNextGamenNo, agblnDebugMode)
                Exit For
            End if
        Next
    else
        '次へボタン、および初期表示
        xStepCount = 1
        If (aplngSourceGamenNo = 0) Then
            aplngNextGamenNo = P_CON_GAMEN_NO_1
        Else
            Call csOutputLogDebug("asMakeBaseInformation(tourokuLoad_meisai.asp)", "xStepCount：" & xStepCount, agblnDebugMode)
            '「aplngSourceGamenNo + X_CON_IDX_GAMEN_USE_SABUN」が「次の画面の番号」
            '元画面「3」の場合、画面使用可不可のIDXも「3」なので、スタート（1つ次の画面）のIDXは「元画面番号+1」、そこから「P_CON_GAMEN_NO_MAX」まで1つずつインクリメント
            For xIdx = aplngSourceGamenNo + 1 To P_CON_GAMEN_NO_MAX Step xStepCount
                Call csOutputLogDebug("asMakeBaseInformation(tourokuLoad_meisai.asp)", "次の画面[" & (xIdx) & "]使用有無：" & aplngGamenUsable(xIdx), agblnDebugMode)
                if aplngGamenUsable(xIdx) = "1" then
                    aplngNextGamenNo = xIdx
                    Call csOutputLogDebug("asMakeBaseInformation(tourokuLoad_meisai.asp)", "aplngNextGamenNo決定 = " & aplngNextGamenNo, agblnDebugMode)
                    Exit For
                End if
            Next
        End If
    end if

    '使用画面数プラス（またはマイナス）１
    aplngGamenCountFromFirst = aplngGamenCountFromFirst + xStepCount

    '進捗バー設定
    If aplngNextGamenNo <> P_CON_GAMEN_NO_1 Then
        For xIdx = 2 To P_CON_GAMEN_NO_MAX
            '画面使用無しの場合は進捗バーも無し
            If cLng(aplngGamenUsable(xIdx)) = 0 Then
                aplngProgressBar(xIdx) = 9  '9：使用なし
            Else
                If aplngNextGamenNo = xIdx Then
                    aplngProgressBar(xIdx) = 1  '1：ON（今表示中）
                Else 
                    aplngProgressBar(xIdx) = 0  '2：OFF（使うけど今は違う）
                End If 
            End If
        Next
    End If

    '最終画面判定
    aplngLastGamenFlg = 0
    If aplngGamenCountFromFirst >= cLng(aplngGamenUseFullCount) And _
       aplngSourceGamenNo <> 0 Then
        Call csOutputLogDebug("asMakeBaseInformation(tourokuLoad_meisai.asp)", "最終画面！", agblnDebugMode)
        aplngLastGamenFlg = 1
    End if

    '前へボタン表示判定
    '次に表示する画面よりも「１つ前の画面」を探し出し、その画面が「戻っていい画面か？」で判定
    aplngDisplayPrevButton = P_CON_BUTTON_DISPLAY_NO
    Dim xlngPreGamen
    xlngPreGamen = P_CON_GAMEN_NO_1
    For xIdx = aplngNextGamenNo - 1 To 1 Step -1
        If aplngGamenUsable(xIdx) = 1 Then
            xlngPreGamen = xIdx
            exit for
        End If
    Next
    If xlngPreGamen >= P_CON_GAMEN_NO_3 Then
        aplngDisplayPrevButton = P_CON_BUTTON_DISPLAY_YES
    End If

    '更新ボタン表示非表示
    aplngUpdateButtonFlag = 0
    '最終画面なら更新OK
    If aplngLastGamenFlg = 1 Then
        aplngUpdateButtonFlag = 1
    End If
    '次が「売上区分」「値引区分」「税種類」の場合は、店舗が「０：全店設定」は使わないので、更新OK
    If aplngTenpoCd = 0 Then
        If aplngNextGamenNo = P_CON_GAMEN_NO_7 Or aplngNextGamenNo = P_CON_GAMEN_NO_8 Or aplngNextGamenNo = P_CON_GAMEN_NO_9 Then
            aplngUpdateButtonFlag = 1
        End If
    End If

    '新規／更新判定
    'aplngNewOrUpdModeを設定（画面１の場合のみ実施、それ以外は「画面から渡される値」を引き継ぐ）
    If aplngNextGamenNo = P_CON_GAMEN_NO_1 Then
        if aplngKigyoCd <> 0 Then
            aplngNewOrUpdMode = P_CON_DISPLAY_MODE_UPDATE    '1:更新
        Else
            aplngNewOrUpdMode = P_CON_DISPLAY_MODE_NEW       '0:新規
        End If
    End If

    Call csOutputLogDebug("asMakeBaseInformation(tourokuLoad_meisai.asp)", "aplngNextGamenNo:" & aplngNextGamenNo , agblnDebugMode)
    Call csOutputLogDebug("asMakeBaseInformation(tourokuLoad_meisai.asp)", "aplngGamenUseFullCount:" & aplngGamenUseFullCount , agblnDebugMode)
    Call csOutputLogDebug("asMakeBaseInformation(tourokuLoad_meisai.asp)", "aplngSourceGamenNo:" & aplngSourceGamenNo , agblnDebugMode)
    Call csOutputLogDebug("asMakeBaseInformation(tourokuLoad_meisai.asp)", "aplngGamenCountFromFirst:" & aplngGamenCountFromFirst , agblnDebugMode)

End Sub


Function afMkdir(byVal vstrPath)
'************************************************************************
'*  関数名      : afMkdir()
'*  機能概要    : フォルダの存在チェックおよび作成の実処理
'*  引数        : byval vstrPath：作成対象ファイルパス
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    Dim xobjFSO
    Dim xstrParentPath

    afMkdir = false
On Error Resume Next

    Call csOutputLogDebug("afMkdir(tourokuLoad_meisai.asp)", "afMkdir開始：Path：" & vstrPath, agblnDebugMode)            
    If (vstrPath = "") Then
        Call csOutputLogDebug("afMkdir(tourokuLoad_meisai.asp)", "指定パス不正のためエラー終了", agblnDebugMode)            
        Exit Function
    End If
    Set xobjFSO = CreateObject("Scripting.FileSystemObject")

    xstrParentPath = xobjFSO.GetParentFolderName(vstrPath)
        Call csOutputLogDebug("afMkdir(tourokuLoad_meisai.asp)", "親パス確認：" & xstrParentPath, agblnDebugMode)            

    If Not (xobjFSO.FolderExists(xstrParentPath)) Then
        If Not (afMkdir(xstrParentPath)) Then
            xobjFSO = Nothing
            Exit Function
        End If
    End If

    If Not (xobjFSO.FolderExists(vstrPath)) Then
        If (xobjFSO.CreateFolder(vstrPath)) Then
            Call csOutputLogDebug("afMkdir(tourokuLoad_meisai.asp)", "afMkdirにてMkdir 実処理OK：Path：" & vstrPath, agblnDebugMode)        
            apstrMkdirPath = vstrPath
        Else
            xobjFSO = Nothing
            Exit Function
        End If
    End If 

    xobjFSO = Nothing
    afMkdir = true
End Function

Function afUpdateMasterJounalize()
'************************************************************************
'*  関数名      : afUpdateMasterJounalize()
'*  機能概要    : マスタ確定振り分け処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    afUpdateMasterJounalize = false

    '削除（DELETE）
    Dim aplngKeepAirTriq
    aplngKeepAirTriq = 0
    If Not(afDeleteMasterJounalize(aplngKeepAirTriq)) Then
        Exit Function
    End If

    '登録（INSERT）
    If Not(afInsertMasterJounalize()) Then
        Exit Function
    End If
    afUpdateMasterJounalize = true 
End Function



Function afInsertMasterJounalize()
'************************************************************************
'*  関数名      : afInsertMasterJounalize()
'*  機能概要    : マスタ確定振り分け処理（INSERT部分）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************

    afInsertMasterJounalize = false 
    
    '全店設定有り（1）の場合、「管理」は更新しない
    If aplngFollowZenten = 1 Then
        '管理系登録なし
    Else
        Select Case aplngPosType
            Case P_CON_POSTYPE_NECF1OLD
                If Not(afInsertMasterNECI()) Then
                    Exit Function
                End If
            Case P_CON_POSTYPE_CXD
                If Not(afInsertMasterCXDHenkan()) Then
                    Exit Function
                End If
            Case P_CON_POSTYPE_SHARP, P_CON_POSTYPE_FOODADDRESS
                If Not(afInsertMasterTanmatsuHenkan()) Then
                    Exit Function
                End If
            Case Else
                If Not(afInsertMasterKanri()) Then
                    Exit Function
                End If
        End Select
    End If

    '付加
    If Not(afInsertMasterFuka()) Then
        Exit Function
    End If

    '売上区分、値引区分はそれぞれ「画面表示」したあとにしかINSERTしない
    If aplngUriageDispCount > 0 Then
        If Not(afInsertMasterUriageKubun(1)) Then
            Exit Function
        End If
        If Not(afInsertMasterUriageKubun(2)) Then
            Exit Function
        End If
        If Not(afInsertMasterUriageRenkei()) Then
            Exit Function
        End If
    End If
    If aplngNebikiDispCount > 0 Then
        If Not(afInsertMasterNebikiKubun(1)) Then
            Exit Function
        End If
        If Not(afInsertMasterNebikiKubun(2)) Then
            Exit Function
        End If
        If Not(afInsertMasterNebikiRenkei()) Then
            Exit Function
        End If
    End If

    '税種類設定
    If Not afInsertMasterTaxType() Then
        Exit Function
    End If

    '通信系
    If aplngKeiroCd <> 0 And aplngRunSotsu <> P_CON_SOTSU_CREATED Then 
        If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_PUTGET, 0)) = P_CON_PUTGETTYPE_GET Then
            '全店設定の場合、データ登録はしない
            If aplngTenpoCd = 0 And _ 
               cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_CONFIG, 0)) = P_CON_CONFIG_BY_TENPO Then
                '全店設定の場合、店舗単位の作成はしない
                afInsertMasterJounalize = True
                Exit Function
            End If

            If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_CONFIG, 0)) = P_CON_CONFIG_BY_TENPO Then
                '疎通状態取得
                If Not afGetSotsuResult() Then
                    Exit Function
                End If
                If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_TSUSHIN, 0)) = P_CON_TSUSHIN_FTP Then
                    'MNT_FTP接続管理
                    If Not(afInsertMasterFtpKanri_ByTenpo()) Then
                        Exit Function
                    End If    
                Else
                    'Z_AirTriq管理対象
                    If Not(afInsertMasterAirTriq_ByTenpo()) Then
                        Exit Function
                    End If    
                End If
            ElseIf cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_CONFIG, 0)) = P_CON_CONFIG_BY_KIGYO Then
                If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_TSUSHIN, 0)) = P_CON_TSUSHIN_FTP Then
                    '企業単位処理
                    '疎通状態取得
                    If Not afGetSotsuResult_ByKigyo() Then
                        Exit Function
                    End If
                    'MNT_FTP接続管理
                    If Not(afInsertMasterFtpKanri_ByKigyo()) Then
                        Exit Function
                    End If
                End If
            ElseIf cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_CONFIG, 0)) = P_CON_CONFIG_NOT_SET Then
                'NOTSET（作成しない）設定
            End If
        End If
    End If

    afInsertMasterJounalize = true

End Function




Function afInsertMasterNECI()
'************************************************************************
'*  関数名      : afInsertMasterNECI
'*  機能概要    : M_NECIﾃﾞｰﾀ取込管理へINSERT
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertMasterNECI = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [M_NECIﾃﾞｰﾀ取込管理] ( "
    xSql = xSql & "       [企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[値引区分ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[売上区分ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別税ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別税ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別席料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別税ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別席料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[処理区分] "
    xSql = xSql & "      ,[ﾕｰｻﾞID] "
    xSql = xSql & "      ,[更新日付] "
    xSql = xSql & ")  "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       [企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[値引区分ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[売上区分ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別税ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別税抜ﾌﾗｸﾞ] "         '項目名が微妙に違うので注意
    xSql = xSql & "      ,[時間別単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別席料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別税ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別単品値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別席料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別値引ﾌﾗｸﾞ] "
    xSql = xSql & "      ,0 AS [処理区分] "
    xSql = xSql & "      ,? AS [ﾕｰｻﾞID] "
    xSql = xSql & "      ,? AS [更新日付] "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & "FROM WM_売上ﾃﾞｰﾀ取込管理 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  SessionID = ? "
    xSql = xSql & "  AND 作成日時 = ? "
    xSql = xSql & "  AND サーバー名 = ? "
    xSql = xSql & "  AND 企業CD = ? "
    xSql = xSql & "  AND 店舗CD = ? "
    xSql = xSql & "  AND POS種別 = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterNECI(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterNECI = True
    Case Else
        'SQL_NG
        afInsertMasterNECI = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertMasterCXDHenkan()
'************************************************************************
'*  関数名      : afInsertMasterCXDHenkan
'*  機能概要    : M_ｼｽﾃﾑ連携企業変換（CXD用）へINSERT
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 18.7.6 No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertMasterCXDHenkan = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [M_ｼｽﾃﾑ連携企業変換] ( "
    xSql = xSql & "       [POS区分]"
    xSql = xSql & "      ,[提供会社コード]"
    xSql = xSql & "      ,[企業CD]"
    xSql = xSql & "      ,[店舗CD]"
    xSql = xSql & "      ,[ASPIT企業CD]"
    xSql = xSql & "      ,[ASPIT店舗CD]"
    xSql = xSql & "      ,[備考]"
    xSql = xSql & "      ,[ﾒﾆｭｰCD取得元区分] "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[支払明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[取消明細取込ﾌﾗｸﾞ] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       [POS種別] AS [POS区分] "
    xSql = xSql & "      ,0 AS 提供会社コード "
    xSql = xSql & "      ,ISNULL([POS企業CD], 0) AS [企業CD] "
    xSql = xSql & "      ,ISNULL([端末番号], 0) AS [店舗CD] "
    xSql = xSql & "      ,[企業CD] AS [ASPIT企業CD] "
    xSql = xSql & "      ,[店舗CD] AS [ASPIT店舗CD] "
    xSql = xSql & "      ,[項目説明] AS [備考] "
    xSql = xSql & "      ,[ﾒﾆｭｰCD取得元区分] "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[支払明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[取消明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "FROM WM_売上ﾃﾞｰﾀ取込管理 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  SessionID = ? "
    xSql = xSql & "  AND 作成日時 = ? "
    xSql = xSql & "  AND サーバー名 = ? "
    xSql = xSql & "  AND 企業CD = ? "
    xSql = xSql & "  AND 店舗CD = ? "
    xSql = xSql & "  AND POS種別 = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterCXDHenkan(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterCXDHenkan = True
    Case Else
        'SQL_NG
        afInsertMasterCXDHenkan = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertMasterTanmatsuHenkan()
'************************************************************************
'*  関数名      : afInsertMasterTanmatsuHenkan
'*  機能概要    : M_端末番号企業店舗変換へINSERT
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.5.11  No.16_080 売上取込エラー改善（ﾌｰﾄﾞｱﾄﾞﾚｽ）(s-557) by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertMasterTanmatsuHenkan = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [M_端末番号企業店舗変換] ( "
    xSql = xSql & "       [POS種別] "
    xSql = xSql & "      ,[端末番号] "
    xSql = xSql & "      ,[ASPIT企業CD] "
    xSql = xSql & "      ,[ASPIT店舗CD] "
    xSql = xSql & "      ,[ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ税抜区分] "
    xSql = xSql & "      ,[時間別税抜区分] "
    xSql = xSql & "      ,[客層別税抜区分] "
    xSql = xSql & "      ,[消費税端数処理] "
    xSql = xSql & "      ,[時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[支払明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[値引明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾕｰｻﾞID] "
    xSql = xSql & "      ,[更新日付] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       [POS種別] "
    xSql = xSql & "      ,ISNULL([端末番号], 0) AS [端末番号] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別税ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別税抜ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別税ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[消費税端数処理] "
    xSql = xSql & "      ,[時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[時間別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[ﾒﾆｭｰ別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[客層別取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[支払明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,[値引明細取込ﾌﾗｸﾞ] "
    xSql = xSql & "      ,? AS [ﾕｰｻﾞID] "
    xSql = xSql & "      ,? AS [更新日付] "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & "FROM WM_売上ﾃﾞｰﾀ取込管理 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  SessionID = ? "
    xSql = xSql & "  AND 作成日時 = ? "
    xSql = xSql & "  AND サーバー名 = ? "
    xSql = xSql & "  AND 企業CD = ? "
    xSql = xSql & "  AND 店舗CD = ? "
    xSql = xSql & "  AND POS種別 = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterTanmatsuHenkan(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterTanmatsuHenkan = True
    Case Else
        'SQL_NG
        afInsertMasterTanmatsuHenkan = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertMasterKanri()
'************************************************************************
'*  関数名      : afInsertMasterKanri
'*  機能概要    : M_売上ﾃﾞｰﾀ取込管理へINSERT
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 【修正POINT：実績項目追加】
'*                【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.6.26  No.16_077 売上取込エラー改善（POSCUBE) by 吉村み
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertMasterKanri = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO M_売上ﾃﾞｰﾀ取込管理( "
    xSql = xSql & "    企業CD "
    xSql = xSql & "  , 店舗CD "
    xSql = xSql & "  , POS種別 "
    xSql = xSql & "  , 端末番号 "
    xSql = xSql & "  , POS企業CD "
    xSql = xSql & "  , 値引区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別税ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別税ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾁｹｯﾄ税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , 個別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 個別企業受信ﾊﾟｽ "
    xSql = xSql & "  , ﾃﾝﾎﾟｽﾌﾗｸﾞ "
    xSql = xSql & "  , NECACT部門使用区分 "
    xSql = xSql & "  , 時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , INOUT取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称 "
    xSql = xSql & "  , 営業日合算ﾌﾗｸﾞ "
    xSql = xSql & "  , 店舗ﾒﾆｭｰ取込方法 "
    xSql = xSql & "  , 個別結果送信ﾒｰﾙｱﾄﾞﾚｽ "
    xSql = xSql & "  , 上書ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ "
    xSql = xSql & "  , NEC合計値引401取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 券売機設置台数 "
    xSql = xSql & "  , 営業開始時刻 "
    xSql = xSql & "  , 営業時刻区分 "
    xSql = xSql & "  , ｻｰﾊﾞ優先ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別客層取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 支払明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 値引明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾁｹｯﾄ売上取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 取消明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上速報取込ﾌﾗｸﾞ "
    xSql = xSql & "  , TECﾌﾘｰ1集計区分 "
    xSql = xSql & "  , TECﾌﾘｰ2集計区分 "
    xSql = xSql & "  , TECﾌﾘｰ3集計区分 "
    xSql = xSql & "  , TECﾒﾆｭｰ別ﾌﾘｰ集計区分 "
    xSql = xSql & "  , TEC売上税抜計算 "
    xSql = xSql & "  , TEC売上税抜計算端数処理区分 "
    xSql = xSql & "  , poscube軽減税率対応ﾌﾗｸﾞ "
    xSql = xSql & "  , 項目説明 "
    xSql = xSql & "  , ﾏｽﾀﾃﾞｰﾀ連携済ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾕｰｻﾞID "
    xSql = xSql & "  , 更新日付 "
    xSql = xSql & "  , 売上日判断基準日時 "
    xSql = xSql & "  , 売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 日報単品値割引ﾌﾗｸﾞ "
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & "    企業CD "
    xSql = xSql & "  , 店舗CD "
    xSql = xSql & "  , POS種別 "
    xSql = xSql & "  , 端末番号 "
    xSql = xSql & "  , POS企業CD "
    xSql = xSql & "  , 値引区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別税ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別税ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別単品値引ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別席料ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別値引ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾁｹｯﾄ税抜ﾌﾗｸﾞ "
    xSql = xSql & "  , 個別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 個別企業受信ﾊﾟｽ "
    xSql = xSql & "  , ﾃﾝﾎﾟｽﾌﾗｸﾞ "
    xSql = xSql & "  , NECACT部門使用区分 "
    xSql = xSql & "  , 時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , INOUT取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD "
    xSql = xSql & "  , ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称 "
    xSql = xSql & "  , 営業日合算ﾌﾗｸﾞ "
    xSql = xSql & "  , 店舗ﾒﾆｭｰ取込方法 "
    xSql = xSql & "  , 個別結果送信ﾒｰﾙｱﾄﾞﾚｽ "
    xSql = xSql & "  , 上書ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ "
    xSql = xSql & "  , NEC合計値引401取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層別取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 券売機設置台数 "
    xSql = xSql & "  , 営業開始時刻 "
    xSql = xSql & "  , 営業時刻区分 "
    xSql = xSql & "  , ｻｰﾊﾞ優先ﾌﾗｸﾞ "
    xSql = xSql & "  , 時間別客層取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 支払明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 値引明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾁｹｯﾄ売上取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 取消明細取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上速報取込ﾌﾗｸﾞ "
    xSql = xSql & "  , TECﾌﾘｰ1集計区分 "
    xSql = xSql & "  , TECﾌﾘｰ2集計区分 "
    xSql = xSql & "  , TECﾌﾘｰ3集計区分 "
    xSql = xSql & "  , TECﾒﾆｭｰ別ﾌﾘｰ集計区分 "
    xSql = xSql & "  , TEC売上税抜計算 "
    xSql = xSql & "  , TEC売上税抜計算端数処理区分 "
    xSql = xSql & "  , poscube軽減税率対応ﾌﾗｸﾞ "
    xSql = xSql & "  , 項目説明 "
    xSql = xSql & "  , ﾏｽﾀﾃﾞｰﾀ連携済ﾌﾗｸﾞ "
    xSql = xSql & "  , ? AS ﾕｰｻﾞID "
    xSql = xSql & "  , ? AS 更新日付 "
    xSql = xSql & "  , 売上日判断基準日時 "
    xSql = xSql & "  , 売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ "  
    xSql = xSql & "  , 日報単品値割引ﾌﾗｸﾞ "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & "FROM WM_売上ﾃﾞｰﾀ取込管理 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  SessionID = ? "
    xSql = xSql & "  AND 作成日時 = ? "
    xSql = xSql & "  AND サーバー名 = ? "
    xSql = xSql & "  AND 企業CD = ? "
    xSql = xSql & "  AND 店舗CD = ? "
    xSql = xSql & "  AND POS種別 = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterKanri(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterKanri = True
    Case Else
        'SQL_NG
        afInsertMasterKanri = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function


Function afInsertMasterFuka()
'************************************************************************
'*  関数名      : afInsertMasterFuka
'*  機能概要    : M_売上ﾃﾞｰﾀ取込管理_付加情報へINSERT
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertMasterFuka = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO M_売上ﾃﾞｰﾀ取込管理_付加情報( "
    xSql = xSql & "       [企業CD]  "
    xSql = xSql & "      ,[店舗CD]  "
    xSql = xSql & "      ,[POS種別]  "
    xSql = xSql & "      ,[ﾒｰｶｰCD]  "
    xSql = xSql & "      ,[POS機種名]  "
    xSql = xSql & "      ,[経路CD]  "
    xSql = xSql & "      ,[ﾛｸﾞｲﾝID]  "
    xSql = xSql & "      ,[ﾊﾟｽﾜｰﾄﾞ]  "
    xSql = xSql & "      ,[ﾌｫﾙﾀﾞﾊﾟｽ]  "
    xSql = xSql & "      ,[店舗説明]  "
    xSql = xSql & "      ,[集信終了日]  "
    xSql = xSql & "      ,[速報ﾃﾞｰﾀ受信ﾊﾟｽ]  "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系]  "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称]  "
    xSql = xSql & "      ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価]  "
    xSql = xSql & "      ,[税種類設定ﾌﾗｸﾞ]  "
    xSql = xSql & "      ,[新税種類開始日]  "
    xSql = xSql & "      , ﾕｰｻﾞID "
    xSql = xSql & "      , 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "SELECT "
    xSql = xSql & "       TBL_付加.[企業CD] "
    xSql = xSql & "      ,TBL_付加.[店舗CD] "
    xSql = xSql & "      ,TBL_付加.[POS種別] "
    xSql = xSql & "      ,TBL_付加.[ﾒｰｶｰCD] "
    xSql = xSql & "      ,TBL_付加.[POS機種名] "
    If (aplngSourceGamenNo = P_CON_GAMEN_NO_1 And aplngKeiroCd = 0) Then
        '画面１からの確定時は、経路を入れる機会がないのでPOS種別から紐づける
        xSql = xSql & "      ,ISNULL(TBL_相関.[経路CD], 0) AS 経路CD "
    Else
        xSql = xSql & "      ,TBL_付加.[経路CD] "
    End If
    xSql = xSql & "      ,TBL_付加.[ﾛｸﾞｲﾝID] "
    xSql = xSql & "      ,TBL_付加.[ﾊﾟｽﾜｰﾄﾞ] "
    xSql = xSql & "      ,TBL_付加.[ﾌｫﾙﾀﾞﾊﾟｽ] "
    xSql = xSql & "      ,TBL_付加.[店舗説明] "
    xSql = xSql & "      ,TBL_付加.[集信終了日] "
    xSql = xSql & "      ,TBL_付加.[速報ﾃﾞｰﾀ受信ﾊﾟｽ] "
    xSql = xSql & "      ,TBL_付加.[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系] "
    xSql = xSql & "      ,TBL_付加.[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称] "
    xSql = xSql & "      ,TBL_付加.[ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価] "
    xSql = xSql & "      ,TBL_付加.[税種類設定ﾌﾗｸﾞ] "
    xSql = xSql & "      ,TBL_付加.[新税種類開始日] "
    xSql = xSql & "      , ? AS ﾕｰｻﾞID "
    xSql = xSql & "      , ? AS 更新日付 "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & "FROM [WM_売上ﾃﾞｰﾀ取込管理_付加情報] TBL_付加 WITH(NOLOCK) "

    If (aplngSourceGamenNo = P_CON_GAMEN_NO_1) Then
        xSql = xSql & "  LEFT JOIN ("
        xSql = xSql & "    SELECT TOP 1 "
        xSql = xSql & "      POS種別 "
        xSql = xSql & "      , 企業CD "
        xSql = xSql & "      , MAX(経路CD) AS 経路CD "
        xSql = xSql & "    FROM (" & afGetSqlKeiroSoukanWithKigyo(xParameterList) & ") TBL_経路相関 "
        xSql = xSql & "    WHERE POS種別 = ? "
        Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
        xSql = xSql & "    GROUP BY POS種別, 企業CD "
        xSql = xSql & "    ORDER BY 企業CD DESC "
        xSql = xSql & "  ) TBL_相関 "
        xSql = xSql & "    ON TBL_付加.POS種別 = TBL_相関.POS種別 "
    End If
    xSql = xSql & "WHERE  "
    xSql = xSql & "  SessionID = ? "
    xSql = xSql & "  AND 作成日時 = ? "
    xSql = xSql & "  AND サーバー名 = ? "
    xSql = xSql & "  AND TBL_付加.企業CD = ? "
    xSql = xSql & "  AND TBL_付加.店舗CD = ? "
    xSql = xSql & "  AND TBL_付加.POS種別 = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterFuka(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterFuka = True
    Case Else
        'SQL_NG
        afInsertMasterFuka = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertMasterUriageKubun(byval vTargetTable)
'************************************************************************
'*  関数名      : afInsertMasterUriageKubun()
'*  機能概要    : M_売上区分をWM_売上区分から作成する
'*  引数        : vTargetTable…1：無印、2：2
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertMasterUriageKubun = False
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    If vTargetTable = 2 Then
        xSql = xSql & "INSERT INTO [M_売上区分2]( "
    Else
        xSql = xSql & "INSERT INTO [M_売上区分]( "
    End If
    xSql = xSql & "       [企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[売上区分CD] "
    xSql = xSql & "      ,[売上区分] "
    xSql = xSql & "      ,[支払項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & "      , ﾕｰｻﾞID "
    xSql = xSql & "      , 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       [企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[売上区分CD] "
    xSql = xSql & "      ,[売上区分] "
    xSql = xSql & "      ,[支払項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & "      , ? AS ﾕｰｻﾞID "
    xSql = xSql & "      , ? AS 更新日付 "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    If vTargetTable = 2 Then
        xSql = xSql & "  FROM [WM_売上区分2] WITH(NOLOCK) "
    Else
        xSql = xSql & "  FROM [WM_売上区分] WITH(NOLOCK) "
    End If
    xSql = xSql & " WHERE  "
    xSql = xSql & "   SessionID    = ? "
    xSql = xSql & "   AND 作成日時 = ? "
    xSql = xSql & "   AND サーバー名 = ? "
    xSql = xSql & "   AND [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterUriageKubun(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterUriageKubun = True
    Case Else
        'SQL_NG
        afInsertMasterUriageKubun = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function


Function afInsertMasterUriageRenkei()
'************************************************************************
'*  関数名      : afInsertMasterUriageRenkei()
'*  機能概要    : M_売上区分連携をWM_売上区分連携から作成する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertMasterUriageRenkei = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [M_売上区分連携]( "
    xSql = xSql & "       [企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[売上区分CD] "
    xSql = xSql & "      ,[POS種別] "
    xSql = xSql & "      ,[外部システム売上コード] "
    xSql = xSql & "      , ﾕｰｻﾞID "
    xSql = xSql & "      , 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       [企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[売上区分CD] "
    xSql = xSql & "      ,[POS種別] "
    xSql = xSql & "      ,[外部システム売上コード] "
    xSql = xSql & "      , ? AS ﾕｰｻﾞID "
    xSql = xSql & "      , ? AS 更新日付 "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & "  FROM [WM_売上区分連携] WITH(NOLOCK) "
    xSql = xSql & " WHERE  "
    xSql = xSql & "   SessionID    = ? "
    xSql = xSql & "   AND 作成日時 = ? "
    xSql = xSql & "   AND サーバー名 = ? "
    xSql = xSql & "   AND [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterUriageRenkei(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterUriageRenkei = True
    Case Else
        'SQL_NG
        afInsertMasterUriageRenkei = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function


Function afInsertMasterNebikiKubun(byval vTargetTable)
'************************************************************************
'*  関数名      : afInsertMasterNebikiKubun()
'*  機能概要    : M_値引区分をWM_値引区分から作成する
'*  引数        : vTargetTable…1：無印、2：2
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertMasterNebikiKubun = False
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    If vTargetTable = 2 Then
        xSql = xSql & "INSERT INTO [M_値引区分2]( "
    Else
        xSql = xSql & "INSERT INTO [M_値引区分]( "
    End If
    xSql = xSql & "       [企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[値引区分CD] "
    xSql = xSql & "      ,[値引区分] "
    xSql = xSql & "      ,[項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & "      , ﾕｰｻﾞID "
    xSql = xSql & "      , 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       [企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[値引区分CD] "
    xSql = xSql & "      ,[値引区分] "
    xSql = xSql & "      ,[項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & "      , ? AS ﾕｰｻﾞID "
    xSql = xSql & "      , ? AS 更新日付 "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    If vTargetTable = 2 Then
        xSql = xSql & "  FROM [WM_値引区分2] WITH(NOLOCK) "
    Else
        xSql = xSql & "  FROM [WM_値引区分] WITH(NOLOCK) "
    End If
    xSql = xSql & " WHERE  "
    xSql = xSql & "   SessionID    = ? "
    xSql = xSql & "   AND 作成日時 = ? "
    xSql = xSql & "   AND サーバー名 = ? "
    xSql = xSql & "   AND [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterNebikiKubun(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterNebikiKubun = True
    Case Else
        'SQL_NG
        afInsertMasterNebikiKubun = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function


Function afInsertMasterNebikiRenkei()
'************************************************************************
'*  関数名      : afInsertMasterNebikiRenkei()
'*  機能概要    : M_値引区分連携をWM_値引区分連携から作成する
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertMasterNebikiRenkei = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [M_値引区分連携]( "
    xSql = xSql & "       [企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[値引区分CD] "
    xSql = xSql & "      ,[外部システム値引コード] "
    xSql = xSql & "      , ﾕｰｻﾞID "
    xSql = xSql & "      , 更新日付 "
    xSql = xSql & ") "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       [企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[値引区分CD] "
    xSql = xSql & "      ,[外部システム値引コード] "
    xSql = xSql & "      , ? AS ﾕｰｻﾞID "
    xSql = xSql & "      , ? AS 更新日付 "
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & "  FROM [WM_値引区分連携] WITH(NOLOCK) "
    xSql = xSql & " WHERE  "
    xSql = xSql & "   SessionID    = ? "
    xSql = xSql & "   AND 作成日時 = ? "
    xSql = xSql & "   AND サーバー名 = ? "
    xSql = xSql & "   AND [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterNebikiRenkei(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterNebikiRenkei = True
    Case Else
        'SQL_NG
        afInsertMasterNebikiRenkei = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function

Function afInsertMasterTaxType()
'************************************************************************
'*  関数名      : afInsertMasterTaxType
'*  機能概要    : M_売上ﾃﾞｰﾀ取込_税種類設定へINSERT
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afInsertMasterTaxType = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & " INSERT INTO M_売上ﾃﾞｰﾀ取込_税種類設定 ("
    xSql = xSql & "   企業CD"
    xSql = xSql & "   , 店舗CD"
    xSql = xSql & "   , POS種別"
    xSql = xSql & "   , 税種類CD"
    xSql = xSql & "   , 税種類名称"
    xSql = xSql & "   , 消費税区分"
    xSql = xSql & "   , 消費税率区分"
    xSql = xSql & "   , 新消費税区分"
    xSql = xSql & "   , 新消費税率区分"
    xSql = xSql & "   , ﾕｰｻﾞID"
    xSql = xSql & "   , 更新日付"
    xSql = xSql & " )"
    xSql = xSql & " SELECT"
    xSql = xSql & "   企業CD"
    xSql = xSql & "   , 店舗CD"
    xSql = xSql & "   , POS種別"
    xSql = xSql & "   , 税種類CD"
    xSql = xSql & "   , 税種類名称"
    xSql = xSql & "   , 消費税区分"
    xSql = xSql & "   , 消費税率区分"
    xSql = xSql & "   , 新消費税区分"
    xSql = xSql & "   , 新消費税率区分"
    xSql = xSql & "   , ? AS ﾕｰｻﾞID"
    xSql = xSql & "   , ? AS 更新日付"
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & " FROM WM_売上ﾃﾞｰﾀ取込_税種類設定 WITH(NOLOCK)"
    xSql = xSql & " WHERE"
    xSql = xSql & "  作成日時 = ?"
    xSql = xSql & "  AND AspitID = ?"
    xSql = xSql & "  AND 企業CD = ?"
    xSql = xSql & "  AND 店舗CD = ?"
    xSql = xSql & "  AND POS種別 = ?"
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrAspitID, 60)        'AspitID, varchar(60)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterTaxType(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterTaxType = True
    Case Else
        'SQL_NG
        afInsertMasterTaxType = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afInsertMasterFtpKanri_ByTenpo()
'************************************************************************
'*  関数名      : afInsertMasterFtpKanri_ByTenpo()
'*  機能概要    : FTPの接続情報マスタへのINSERT
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx

    Dim xstrLocalFolder
    Dim xlngResultSotsu

    afInsertMasterFtpKanri_ByTenpo = False

    'ローカルのパス
    xstrLocalFolder = apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_LOCALFOLDER, 0)
    xstrLocalFolder = afReplaceString(xstrLocalFolder,      _     
                                        P_CON_FOLDER_KIGYOCD,  _
                                        cStr(aplngKigyoCd),    _
                                        cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_LOCALFOLDERCHANGEKIGYOCD, 0)), _
                                        8)
    xstrLocalFolder = afReplaceString(xstrLocalFolder,      _     
                                        P_CON_FOLDER_TENPOCD,  _
                                        cStr(aplngTenpoCd),    _
                                        cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_LOCALFOLDERCHANGETENPOCD, 0)), _
                                        4)

    '--SQL--
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    '通信エラー、データ無しの場合、更新対象テーブルは保留テーブル
    If (cLng(apSotsuWork.RecordCnt) = 0) Then
        xSql = xSql & "INSERT INTO [M_売上ﾃﾞｰﾀ取込_FTP保留] ( "
    Else
        If (cLng(apSotsuWork.RecordTbl(P_CON_IDX_WORKSOTSU_RESULT, 0)) = P_CON_SOTSU_RESULTCD_CONNECT) Then
            xSql = xSql & "INSERT INTO [MNT_FTP接続管理] ( "
        Else
            xSql = xSql & "INSERT INTO [M_売上ﾃﾞｰﾀ取込_FTP保留] ( "
        End If
    End If

    xSql = xSql & "    [起動区分] "
    xSql = xSql & "  , [方向] "
    xSql = xSql & "  , [企業CD] "
    xSql = xSql & "  , [店舗CD] "
    xSql = xSql & "  , [通番] "
    xSql = xSql & "  , [FTP_IPｱﾄﾞﾚｽ] "
    xSql = xSql & "  , [FTP_ﾕｰｻﾞID] "
    xSql = xSql & "  , [FTP_ﾊﾟｽﾜｰﾄﾞ] "
    xSql = xSql & "  , [FTP_ﾌｫﾙﾀﾞﾊﾟｽ] "
    xSql = xSql & "  , [ﾛｰｶﾙﾌｫﾙﾀﾞﾊﾟｽ] "
    xSql = xSql & "  , [対象ﾌｧｲﾙ名] "
    xSql = xSql & "  , [保存ﾌｧｲﾙ名] "
    xSql = xSql & "  , [ﾊﾞｯｸｱｯﾌﾟ処理区分] "
    xSql = xSql & "  , [ﾁｪｯｸﾌｧｲﾙ拡張子] "
    xSql = xSql & "  , [取得ﾌｧｲﾙ拡張子] "
    '処理可能時間開始時刻はセットしない
    xSql = xSql & "  , [転送モード] "
    xSql = xSql & "  , [経路CD] "
    xSql = xSql & "  , [ﾕｰｻﾞID] "
    xSql = xSql & "  , [更新日付] "
    xSql = xSql & "  ) VALUES ( "
    xSql = xSql & "    ? "    '[起動区分]
    Call xParameterList.AddNumeric(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_BOOTTYPE, 0) , 2, 0)     '起動区分, numeric(2, 0)
    xSql = xSql & "  , ? "    '[方向]
    Call xParameterList.AddNumeric(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_DIRECTION, 0), 1, 0)     '方向, numeric(1, 0)
    xSql = xSql & "  , ? "    '[企業CD]
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    xSql = xSql & "  , ? "    '[店舗CD]
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "  , ? "    '[通番]
    Call xParameterList.AddNumeric(1, 2, 0)                 '通番（事前に消してるので1固定）, numeric(2, 0)
    xSql = xSql & "  , ? "    '[FTP_IPｱﾄﾞﾚｽ]
    Call xParameterList.AddVarchar(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_IPADDRESS, 0), 50)         'IPｱﾄﾞﾚｽ, varchar(50)
    xSql = xSql & "  , ? "    '[FTP_ﾕｰｻﾞID]
    Call xParameterList.AddVarchar(apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_LOGINID, 0), 50)             'ﾕｰｻﾞｰID, varchar(50)
    xSql = xSql & "  , ? "    '[FTP_ﾊﾟｽﾜｰﾄﾞ]
    Call xParameterList.AddVarchar(apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_PASSWORD, 0), 50)            'ﾊﾟｽﾜｰﾄﾞ, varchar(50)
    xSql = xSql & "  , ? "    '[FTP_ﾌｫﾙﾀﾞﾊﾟｽ]
    Call xParameterList.AddVarchar(apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_FOLDERPATH, 0), 100)         'ﾌｫﾙﾀﾞﾊﾟｽ, varchar(100)
    xSql = xSql & "  , ? "    '[ﾛｰｶﾙﾌｫﾙﾀﾞﾊﾟｽ]
    Call xParameterList.AddVarchar(xstrLocalFolder, 100)                                                'ﾛｰｶﾙﾌｫﾙﾀﾞﾊﾟｽ, varchar(100)
    xSql = xSql & "  , ? "    '[対象ﾌｧｲﾙ名]
    Call xParameterList.AddVarchar(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_TARGETFILENAME, 0), 100)   '対象ﾌｧｲﾙ名, varchar(100)
    xSql = xSql & "  , ? "    '[保存ﾌｧｲﾙ名]
    Call xParameterList.AddVarchar(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_BACKUPFILENAME, 0), 100)   '保存ﾌｧｲﾙ名, varchar(100)
    xSql = xSql & "  , ? "    '[ﾊﾞｯｸｱｯﾌﾟ処理区分]
    Call xParameterList.AddNumeric(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_BACKUPTYPE, 0), 1, 0)      'ﾊﾞｯｸｱｯﾌﾟ処理区分, numeric(1, 0)
    xSql = xSql & "  , ? "    '[ﾁｪｯｸﾌｧｲﾙ拡張子]
    Call xParameterList.AddVarchar(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_CHECKFILEEXT, 0), 10)      'ﾁｪｯｸﾌｧｲﾙ拡張子, varchar(10)
    xSql = xSql & "  , ? "    '[取得ﾌｧｲﾙ拡張子]
    Call xParameterList.AddVarchar(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_GETFILEEXT, 0), 10)        '取得ﾌｧｲﾙ拡張子, varchar(10)
    '処理可能時間開始時刻はセットしない
    xSql = xSql & "  , ? "    '[転送モード]
    Call xParameterList.AddNumeric(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_ASCIIBINARY, 0), 1, 0)     '取得ﾌｧｲﾙ拡張子, numeric(1, 0)
    xSql = xSql & "  , ? "    '[経路CD]
    Call xParameterList.AddNumeric(aplngKeiroCd, 3, 0)                                                  '経路CD, numeric(3, 0)
    xSql = xSql & "  , ? "    '[ﾕｰｻﾞID]
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    xSql = xSql & "  , ? "    '[更新日付]
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & ") "

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterFtpKanri_ByTenpo(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterFtpKanri_ByTenpo = True
    Case Else
        'SQL_NG
        afInsertMasterFtpKanri_ByTenpo = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

    
    Set xParameterList = Nothing

End Function


Function afInsertMasterFtpKanri_ByKigyo()
'************************************************************************
'*  関数名      : afInsertMasterFtpKanri_ByKigyo()
'*  機能概要    : FTPの接続情報マスタへのINSERT（企業単位）
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx

    Dim xlngBootType  
    Dim xlngDirection
    Dim xlngTsuuban
    Dim xlngReserveFlag
    Dim xstrLocalFolder
    Dim xlngResultSotsu

    afInsertMasterFtpKanri_ByKigyo = False

    xlngBootType  = cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_BOOTTYPE, 0))
    xlngDirection = cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_DIRECTION, 0))

    xstrLocalFolder = apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_LOCALFOLDER, 0)
    xstrLocalFolder = afReplaceString(xstrLocalFolder,      _     
                                        P_CON_FOLDER_KIGYOCD,  _
                                        cStr(aplngKigyoCd),    _
                                        cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_LOCALFOLDERCHANGEKIGYOCD, 0)), _
                                        8)
    '置換（__TENPOCD__）企業単位の場合は店舗CDは無し
    xstrLocalFolder = Replace(xstrLocalFolder, P_CON_FOLDER_TENPOCD, "")

    '--SQL--
    Set xParameterList = New ParameterList

    'SQL文
    xSql = ""
    xlngReserveFlag = 1
    '通信エラー、データ無しの場合、更新対象テーブルは保留テーブル
    If (cLng(apSotsuWork.RecordCnt) = 0) Then
        xSql = xSql & "INSERT INTO [M_売上ﾃﾞｰﾀ取込_FTP保留] ( "
    Else
        If (cLng(apSotsuWork.RecordTbl(P_CON_IDX_WORKSOTSU_RESULT, 0)) = P_CON_SOTSU_RESULTCD_CONNECT) Then
            xSql = xSql & "INSERT INTO [MNT_FTP接続管理] ( "
            xlngReserveFlag = 0
        Else
            xSql = xSql & "INSERT INTO [M_売上ﾃﾞｰﾀ取込_FTP保留] ( "
        End If
    End If

    '通番の取得
    xlngTsuuban = afGetUableTsuuban_ByKigyo(xlngBootType, xlngDirection, xlngReserveFlag)

    xSql = xSql & "    [起動区分] "
    xSql = xSql & "  , [方向] "
    xSql = xSql & "  , [企業CD] "
    xSql = xSql & "  , [店舗CD] "
    xSql = xSql & "  , [通番] "
    xSql = xSql & "  , [FTP_IPｱﾄﾞﾚｽ] "
    xSql = xSql & "  , [FTP_ﾕｰｻﾞID] "
    xSql = xSql & "  , [FTP_ﾊﾟｽﾜｰﾄﾞ] "
    xSql = xSql & "  , [FTP_ﾌｫﾙﾀﾞﾊﾟｽ] "
    xSql = xSql & "  , [ﾛｰｶﾙﾌｫﾙﾀﾞﾊﾟｽ] "
    xSql = xSql & "  , [対象ﾌｧｲﾙ名] "
    xSql = xSql & "  , [保存ﾌｧｲﾙ名] "
    xSql = xSql & "  , [ﾊﾞｯｸｱｯﾌﾟ処理区分] "
    xSql = xSql & "  , [ﾁｪｯｸﾌｧｲﾙ拡張子] "
    xSql = xSql & "  , [取得ﾌｧｲﾙ拡張子] "
    '処理可能時間開始時刻はセットしない
    xSql = xSql & "  , [転送モード] "
    xSql = xSql & "  , [経路CD] "
    xSql = xSql & "  , [ﾕｰｻﾞID] "
    xSql = xSql & "  , [更新日付] "
    xSql = xSql & "  ) VALUES ( "
    xSql = xSql & "    ? "    '[起動区分]
    Call xParameterList.AddNumeric(xlngBootType , 2, 0)     '起動区分, numeric(2, 0)
    xSql = xSql & "  , ? "    '[方向]
    Call xParameterList.AddNumeric(xlngDirection, 1, 0)    '方向, numeric(1, 0)
    xSql = xSql & "  , ? "    '[企業CD]
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    xSql = xSql & "  , ? "    '[店舗CD]
    Call xParameterList.AddNumeric(0, 4, 0)                 '店舗CD「0」固定, numeric(4, 0)
    xSql = xSql & "  , ? "    '[通番]
    Call xParameterList.AddNumeric(xlngTsuuban, 2, 0)       '通番, numeric(2, 0)
    xSql = xSql & "  , ? "    '[FTP_IPｱﾄﾞﾚｽ]
    Call xParameterList.AddVarchar(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_IPADDRESS, 0), 50)         'IPｱﾄﾞﾚｽ, varchar(50)
    xSql = xSql & "  , ? "    '[FTP_ﾕｰｻﾞID]
    Call xParameterList.AddVarchar(apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_LOGINID, 0), 50)             'ﾕｰｻﾞｰID, varchar(50)
    xSql = xSql & "  , ? "    '[FTP_ﾊﾟｽﾜｰﾄﾞ]
    Call xParameterList.AddVarchar(apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_PASSWORD, 0), 50)            'ﾊﾟｽﾜｰﾄﾞ, varchar(50)
    xSql = xSql & "  , ? "    '[FTP_ﾌｫﾙﾀﾞﾊﾟｽ]
    Call xParameterList.AddVarchar(apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_FOLDERPATH, 0), 100)         'ﾌｫﾙﾀﾞﾊﾟｽ, varchar(100)
    xSql = xSql & "  , ? "    '[ﾛｰｶﾙﾌｫﾙﾀﾞﾊﾟｽ]
    Call xParameterList.AddVarchar(xstrLocalFolder, 100)                                                'ﾛｰｶﾙﾌｫﾙﾀﾞﾊﾟｽ, varchar(100)
    xSql = xSql & "  , ? "    '[対象ﾌｧｲﾙ名]
    Call xParameterList.AddVarchar(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_TARGETFILENAME, 0), 100)   '対象ﾌｧｲﾙ名, varchar(100)
    xSql = xSql & "  , ? "    '[保存ﾌｧｲﾙ名]
    Call xParameterList.AddVarchar(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_BACKUPFILENAME, 0), 100)   '保存ﾌｧｲﾙ名, varchar(100)
    xSql = xSql & "  , ? "    '[ﾊﾞｯｸｱｯﾌﾟ処理区分]
    Call xParameterList.AddNumeric(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_BACKUPTYPE, 0), 1, 0)      'ﾊﾞｯｸｱｯﾌﾟ処理区分, numeric(1, 0)
    xSql = xSql & "  , ? "    '[ﾁｪｯｸﾌｧｲﾙ拡張子]
    Call xParameterList.AddVarchar(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_CHECKFILEEXT, 0), 10)      'ﾁｪｯｸﾌｧｲﾙ拡張子, varchar(10)
    xSql = xSql & "  , ? "    '[取得ﾌｧｲﾙ拡張子]
    Call xParameterList.AddVarchar(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_GETFILEEXT, 0), 10)        '取得ﾌｧｲﾙ拡張子, varchar(10)
    '処理可能時間開始時刻はセットしない
    xSql = xSql & "  , ? "    '[転送モード]
    Call xParameterList.AddNumeric(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_ASCIIBINARY, 0), 1, 0)     '取得ﾌｧｲﾙ拡張子, numeric(1, 0)
    xSql = xSql & "  , ? "    '[経路CD]
    Call xParameterList.AddNumeric(aplngKeiroCd, 3, 0)                                                  '経路CD, numeric(3, 0)
    xSql = xSql & "  , ? "    '[ﾕｰｻﾞID]
    Call xParameterList.AddVarchar(Session("LogonID"), 8)   'ﾕｰｻﾞID
    xSql = xSql & "  , ? "    '[更新日付]
    Call xParameterList.AddVarchar(cfSetDatetime(), 19)     '更新日付
    xSql = xSql & ") "

    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterFtpKanri_ByKigyo(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertMasterFtpKanri_ByKigyo = True
    Case Else
        'SQL_NG
        afInsertMasterFtpKanri_ByKigyo = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select

    
    Set xParameterList = Nothing

End Function


Function afGetUableTsuuban_ByKigyo(byVal vlngBootKubun, byVal vlngDirection, byVal vlngReserveFlag)
'************************************************************************
'*  関数名      : afGetUableTsuuban_ByKigyo()
'*  機能概要    : 企業単位設定時の、使用可能な通番（使用最大値＋１）の取得
'*  引数        : vlngBootKubun  :指定の起動区分
'*              : vlngDirection  :指定の方向
'*              : vlngReserveFlag:保留か否か（1：保留、0：保留でない）
'*  戻り値      : 使用可能な通番
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afGetUableTsuuban_ByKigyo = 0
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  ISNULL(TBL_通番取得.通番, 0) + 1 AS 使用通番 "
    xSql = xSql & "FROM "
    xSql = xSql & "( "
    xSql = xSql & "  SELECT "
    xSql = xSql & "    MAX(通番) AS 通番  "
    If vlngReserveFlag = 0 Then
        xSql = xSql & "  FROM MNT_FTP接続管理 WITH(NOLOCK) "
    Else
        xSql = xSql & "  FROM M_売上ﾃﾞｰﾀ取込_FTP保留 WITH(NOLOCK) "
    End If
    xSql = xSql & "  WHERE "
    xSql = xSql & "    起動区分 = ? "
    xSql = xSql & "    AND 方向 = ? "
    xSql = xSql & "    AND 企業CD = ? "
    xSql = xSql & "    AND 店舗CD = 0 "
    xSql = xSql & ") AS TBL_通番取得 "

    Call xParameterList.AddNumeric(vlngBootKubun, 2, 0)      '起動区分, numeric(2, 0)
    Call xParameterList.AddNumeric(vlngDirection, 1, 0)      '方向, numeric(1, 0)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)       '企業CD, numeric(8, 0)
    
    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetUableTsuuban_ByKigyo(tourokuLoad_meisai.asp)")

    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afGetUableTsuuban_ByKigyo = cLng(xDbResult.RecordTbl(0, 0))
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
    
End Function


Function afInsertMasterAirTriq_ByTenpo()
'************************************************************************
'*  関数名      : afInsertMasterAirTriq_ByTenpo()
'*  機能概要    : AirTriqの接続情報マスタへのINSERT
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    Dim xKetaOne
    Dim xstrKigyoTenpoServerPath
    Dim xstrKigyoTenpoLocalPath

    afInsertMasterAirTriq_ByTenpo = False
    xKetaOne = afGetMinimumCountGroup()
    If xKetaOne = 0 Then
        Exit Function
    End If

    Set xParameterList = New ParameterList

    'ループ（１週目がLOCALDATA、２週目がMASTER）
    For xIdx = 1 To 2
        xParameterList.Clear()

        'SQL文
        xSql = ""
        '通信エラー、データ無しの場合、更新対象テーブルは保留テーブル
        If (cLng(apSotsuWork.RecordCnt) = 0) Then
            xSql = xSql & "INSERT INTO [M_売上ﾃﾞｰﾀ取込_AirTriq保留] ( "
        Else
            If (cLng(apSotsuWork.RecordTbl(P_CON_IDX_WORKSOTSU_RESULT, 0)) = P_CON_SOTSU_RESULTCD_CONNECT) Then
                xSql = xSql & "INSERT INTO [Z_AirTriq管理対象]( "
            Else
                xSql = xSql & "INSERT INTO [M_売上ﾃﾞｰﾀ取込_AirTriq保留] ( "
            End If
        End If
        xSql = xSql & "       [処理ｸﾞﾙｰﾌﾟ] "
        xSql = xSql & "      ,[企業CD] "
        xSql = xSql & "      ,[店舗CD] "
        xSql = xSql & "      ,[AirTriqﾃﾞｨﾚｸﾄﾘﾊﾟｽ] "
        xSql = xSql & "      ,[Aspitﾃﾞｨﾚｸﾄﾘﾊﾟｽ] "
        xSql = xSql & "      ,[ﾕｰｻﾞID]"
        xSql = xSql & "      ,[ﾊﾟｽﾜｰﾄﾞ]"
        xSql = xSql & ") VALUES ("
        xSql = xSql & "       ? " '[処理ｸﾞﾙｰﾌﾟ]
        Call xParameterList.AddNumeric((xIdx * 10) + xKetaOne, 2, 0)
        xSql = xSql & "      ,? " '[企業CD]
        Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)
        xSql = xSql & "      ,? " '[店舗CD]
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)
        xSql = xSql & "      ,? " '[AirTriqﾃﾞｨﾚｸﾄﾘﾊﾟｽ]
        xSql = xSql & "      ,? " '[Aspitﾃﾞｨﾚｸﾄﾘﾊﾟｽ]
        xSql = xSql & "      ,? " '[ﾕｰｻﾞID]
        xSql = xSql & "      ,? " '[ﾊﾟｽﾜｰﾄﾞ]
        xSql = xSql & " ) "
        If aplngTenpoCd = 0 Then
            '全店設定（店舗0）の場合は、ファイルパスに「0」は不要
            xstrKigyoTenpoServerPath = cStr(aplngKigyoCd)
            xstrKigyoTenpoLocalPath  = cStr(aplngKigyoCd)
        Else
            xstrKigyoTenpoServerPath = cStr(aplngKigyoCd) & "/" & cStr(aplngTenpoCd)
            xstrKigyoTenpoLocalPath  = cStr(aplngKigyoCd) & "\" & cStr(aplngTenpoCd)
        End If
        If xIdx = 1 Then
            Call xParameterList.AddVarchar(P_CON_AIRTRIQ_SERVERPATH_LOCALDATA & xstrKigyoTenpoServerPath, 50)
            Call xParameterList.AddVarchar(P_CON_AIRTRIQ_LOCALPATH_LOCALDATA  & xstrKigyoTenpoLocalPath, 50)
            Call xParameterList.AddVarchar(P_CON_AIRTRIQ_USERID_LOCALDATA  , 20)
            Call xParameterList.AddVarchar(P_CON_AIRTRIQ_PASSWORD_LOCALDATA, 8)
        Else
            Call xParameterList.AddVarchar(P_CON_AIRTRIQ_SERVERPATH_MASTER & xstrKigyoTenpoServerPath, 50)
            Call xParameterList.AddVarchar(P_CON_AIRTRIQ_LOCALPATH_MASTER  & xstrKigyoTenpoLocalPath, 50)
            Call xParameterList.AddVarchar(P_CON_AIRTRIQ_USERID_MASTER  , 20)
            Call xParameterList.AddVarchar(P_CON_AIRTRIQ_PASSWORD_MASTER, 8)
        End If

        Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertMasterAirTriq_ByTenpo(tourokuLoad_meisai.asp)")
        Select Case xDBResult.Code
        Case SQL_SUCCESS
            afInsertMasterAirTriq_ByTenpo = True
        Case Else
            'SQL_NG
            afInsertMasterAirTriq_ByTenpo = False
            If xDBResult.IsSystemRetryPossible() Then
                aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
            Else
                aplngResultCode = G_CON_RESULT_CODE_NG
            End If
        End Select

    Next
    
    Set xParameterList = Nothing

End Function




Function afGetTorikomiInfoJisseki()
'************************************************************************
'*  関数名      : afGetTorikomiInfoJisseki()
'*  機能概要    : 売上実績取込設定の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 【修正POINT：実績項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.5.11  No.16_099 売上速報対応（ASPIT標準）(s-597) by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetTorikomiInfoJisseki = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT TOP 1 [MNT_売上ﾃﾞｰﾀ取込_取込ﾌﾗｸﾞ].[POS種別]"
    xSql = xSql & "       ,[MNT_売上ﾃﾞｰﾀ取込_取込ﾌﾗｸﾞ].[企業CD]"
    xSql = xSql & "       ,[時間別取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[ﾒﾆｭｰ別取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[客層別取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[時間別客層取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[支払明細取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[値引明細取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[ﾁｹｯﾄ売上取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[INOUT取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[取消明細取込ﾌﾗｸﾞ]"
    '全店設定または速報取込できない経路のとき[売上速報取込ﾌﾗｸﾞ]は取り込まない(=0)で固定
    If apstrSetKanri(P_CON_IDX_WORKKANRI_TENPOCD) = "0" Then
        xSql = xSql & "       ,0"
    Else
        xSql = xSql & "       ,CASE WHEN [MNT_売上ﾃﾞｰﾀ取込POS種別経路相関].[速報ﾌｫﾙﾀﾞﾊﾟｽ] = '' THEN 0 ELSE [売上速報取込ﾌﾗｸﾞ] END"
    End If
    xSql = xSql & "       ,[ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[客層ﾏｽﾀ取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[値引区分ﾏｽﾀ取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[売上区分ﾏｽﾀ取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ]"
    xSql = xSql & " FROM [MNT_売上ﾃﾞｰﾀ取込_取込ﾌﾗｸﾞ] WITH(NOLOCK) "
    xSql = xSql & " LEFT JOIN [MNT_売上ﾃﾞｰﾀ取込POS種別経路相関] WITH(NOLOCK) "
    xSql = xSql & " ON [MNT_売上ﾃﾞｰﾀ取込_取込ﾌﾗｸﾞ].[POS種別] = [MNT_売上ﾃﾞｰﾀ取込POS種別経路相関].[POS種別] "
    xSql = xSql & " AND [MNT_売上ﾃﾞｰﾀ取込_取込ﾌﾗｸﾞ].[企業CD] = [MNT_売上ﾃﾞｰﾀ取込POS種別経路相関].[企業CD] "
    xSql = xSql & " AND [MNT_売上ﾃﾞｰﾀ取込POS種別経路相関].[経路CD] = ? "
    xSql = xSql & " WHERE [MNT_売上ﾃﾞｰﾀ取込_取込ﾌﾗｸﾞ].POS種別 = ?  "
    xSql = xSql & " AND   [MNT_売上ﾃﾞｰﾀ取込_取込ﾌﾗｸﾞ].[企業CD] IN (0, ?) "
    xSql = xSql & " ORDER BY [MNT_売上ﾃﾞｰﾀ取込_取込ﾌﾗｸﾞ].[企業CD] DESC "
    Call xParameterList.AddNumeric(apstrSetFuka(P_CON_IDX_WORKFUKA_KEIROCD), 3, 0)      '経路CD, numeric(3, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    
    Set apJisseki = cfSelectArrayData(xSql, xParameterList, "afGetTorikomiInfoJisseki(tourokuLoad_meisai.asp)")

    Select Case apJisseki.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apJisseki.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetTorikomiInfoJisseki = True


End Function


Function afGetTorikomiInfoDetail()
'************************************************************************
'*  関数名      : afGetTorikomiInfoDetail()
'*  機能概要    : 詳細設定（共通）の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetTorikomiInfoDetail = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT [POS種別]"
    xSql = xSql & "       ,[企業CD]"
    xSql = xSql & "       ,[時間別税抜ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[時間別単品値引ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[時間別値引ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[時間別席料ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[ﾒﾆｭｰ別税ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[客層別税ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[客層別単品値引ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[客層別値引ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[客層別席料ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[ﾁｹｯﾄ税抜ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[個別取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[個別企業受信ﾊﾟｽ]"
    xSql = xSql & "       ,[ﾃﾝﾎﾟｽﾌﾗｸﾞ]"
    xSql = xSql & "       ,[NECACT部門使用区分]"
    xSql = xSql & "       ,[ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD]"
    xSql = xSql & "       ,[ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD]"
    xSql = xSql & "       ,[ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称]"
    xSql = xSql & "       ,[営業日合算ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[店舗ﾒﾆｭｰ取込方法]"
    xSql = xSql & "       ,[個別結果送信ﾒｰﾙｱﾄﾞﾚｽ]"
    xSql = xSql & "       ,[上書ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[NEC合計値引401取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[ﾒﾆｭｰCD取得元区分]"
    xSql = xSql & "       ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系]"
    xSql = xSql & "       ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称]"
    xSql = xSql & "       ,[ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価]"
    xSql = xSql & "       ,[営業開始時刻]"
    xSql = xSql & "       ,[営業時刻区分]"
    xSql = xSql & "       ,[消費税端数処理区分]"
    xSql = xSql & "       ,[TECﾌﾘｰ1集計区分]"
    xSql = xSql & "       ,[TECﾌﾘｰ2集計区分]"
    xSql = xSql & "       ,[TECﾌﾘｰ3集計区分]"
    xSql = xSql & "       ,[TECﾒﾆｭｰ別ﾌﾘｰ集計区分]"
    xSql = xSql & "       ,[TEC売上税抜計算]"
    xSql = xSql & "       ,[TEC売上税抜計算端数処理区分]"
    xSql = xSql & "       ,[poscube軽減税率対応ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[売上日判断基準日時]"
    xSql = xSql & "       ,[日報単品値割引ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[ﾕｰｻﾞID]"
    xSql = xSql & "       ,[更新日付]"
    xSql = xSql & "   FROM [MNT_売上ﾃﾞｰﾀ取込_詳細ﾌﾗｸﾞ] WITH(NOLOCK) "
    xSql = xSql & " WHERE POS種別 = ?  "
    xSql = xSql & " AND   企業CD IN (0, ?) "
    xSql = xSql & " ORDER BY 企業CD ASC"
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    
    Set apDetail = cfSelectArrayData(xSql, xParameterList, "afGetTorikomiInfoDetail(tourokuLoad_meisai.asp)")
    Select Case apDetail.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apDetail.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetTorikomiInfoDetail = True

End Function


Function afGetJissekiChohyoSoukan()
'************************************************************************
'*  関数名      : afGetJissekiChohyoSoukan()
'*  機能概要    : 売上実績と帳票の相関情報の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 【修正POINT：実績項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetJissekiChohyoSoukan = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT [帳票出力処理ID]"
    xSql = xSql & "       ,[帳票表示名称]"
    xSql = xSql & "       ,[表示順]"
    xSql = xSql & "       ,[初期表示値]"
    xSql = xSql & "       ,[時間別取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[ﾒﾆｭｰ別取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[時間別ﾒﾆｭｰ取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[客層別取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[時間別客層取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[支払明細取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[値引明細取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[ﾁｹｯﾄ売上取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[ｸﾚｼﾞｯﾄ売上取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[INOUT取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[取消明細取込ﾌﾗｸﾞ]"
    xSql = xSql & "       ,[売上速報取込ﾌﾗｸﾞ]"
    xSql = xSql & "   FROM [MNT_売上ﾃﾞｰﾀ取込_取込ﾌﾗｸﾞ帳票相関] WITH(NOLOCK) "
    xSql = xSql & " ORDER BY 表示順 ASC "
    
    Set apJissekiChohyoSoukan = cfSelectArrayData(xSql, xParameterList, "afGetJissekiChohyoSoukan(tourokuLoad_meisai.asp)")

    Select Case apJissekiChohyoSoukan.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apJissekiChohyoSoukan.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetJissekiChohyoSoukan = True

End Function


Function afGetTorikomiInfoMaster()
'************************************************************************
'*  関数名      : afGetTorikomiInfoMaster()
'*  機能概要    : マスタの取込情報の取得
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetTorikomiInfoMaster = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT TOP 1 "
    xSql = xSql & "    ﾒﾆｭｰﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰ部門ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 客層ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 値引区分ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ｸﾚｼﾞｯﾄ会社ﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , 売上ﾁｹｯﾄﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "  , ﾒﾆｭｰｸﾞﾙｰﾌﾟﾏｽﾀ取込ﾌﾗｸﾞ "
    xSql = xSql & "FROM MNT_売上ﾃﾞｰﾀ取込_取込ﾌﾗｸﾞ WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "      POS種別 = ? "
    xSql = xSql & "  AND 企業CD IN (0, ?) "
    xSql = xSql & "ORDER BY "
    xSql = xSql & "  企業CD DESC "
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    
    Set apMaster = cfSelectArrayData(xSql, xParameterList, "afGetTorikomiInfoMaster(tourokuLoad_meisai.asp)")
    Select Case apMaster.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apMaster.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetTorikomiInfoMaster = True

End Function


Function afCheckSotsuRunOrNot()
'************************************************************************
'*  関数名      : afCheckSotsuRunOrNot()
'*  機能概要    : 疎通処理の実施有無判定
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    Dim xstrUserID
    Dim xstrPassword
    Dim xstrServerPath

    afCheckSotsuRunOrNot = false

    Call csOutputLogDebug("afCheckSotsuRunOrNot(tourokuLoad_meisai.asp)", "疎通実処理判定", agblnDebugMode)

    xstrUserID     = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_LOGINID, 0)
    xstrPassword   = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_PASSWORD, 0)
    xstrServerPath = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_FOLDERPATH, 0)

    '経路設定不要の場合は終了
    If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_CONFIG, 0)) = P_CON_CONFIG_NOT_SET Then
        aplngRunSotsu = P_CON_SOTSU_NEEDNOT
        afCheckSotsuRunOrNot = true
        Exit Function
    End If

    '全店設定の場合は、店舗単位なら不要
    If aplngTenpoCd = 0 And cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_CONFIG, 0)) = P_CON_CONFIG_BY_TENPO Then
        aplngRunSotsu = P_CON_SOTSU_NEEDNOT
        afCheckSotsuRunOrNot = true
        Exit Function
    End If

    'すでに経路のデータが作成できている場合は、疎通不要（接続済み）のため、作成済みかチェック
    If Not afCheckExistConnectedData(xstrUserID, xstrPassword, xstrServerPath) Then
        Exit Function
    End If

    If aplngRunSotsu = P_CON_SOTSU_CREATED Then
        '前回の「疎通OKデータ」があるかどうか判定
        If Not afCheckExistBeforeSotsuOKData(xstrUserID, xstrPassword, xstrServerPath) Then
            Exit Function
        End If
    End If

    If aplngRunSotsu = P_CON_SOTSU_ALREADY Or aplngRunSotsu = P_CON_SOTSU_CREATED Then
    Else
        '「前回のOKデータが無い」場合は、要否を改めて判断
        If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_PUTGET, 0)) = P_CON_PUTGETTYPE_PUT Then
            aplngRunSotsu = P_CON_SOTSU_NEEDNOT
        Else
            aplngRunSotsu = P_CON_SOTSU_NEED
        End If
    End If

    afCheckSotsuRunOrNot = true

End Function

Function afCheckExistBeforeSotsuOKData(byVal vstrUserID, byVal vstrPassword, byVal vstrServerPath)
'************************************************************************
'*  関数名      : afCheckExistBeforeSotsuOKData
'*  機能概要    : 同一企業、店舗、経路に対する事前疎通データの有無確認
'*  引数        : vstrUserID    ：ログインユーザーID
'*              : vstrPassword  ：パスワード
'*              : vstrServerPath：接続後ホームからのフォルダ相対パス
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afCheckExistBeforeSotsuOKData = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT TOP 1 "
    xSql = xSql & "       [SESSIONID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[経路CD] "
    xSql = xSql & "      ,[経路名称] "
    xSql = xSql & "      ,[PUTGET種類] "
    xSql = xSql & "      ,[通信種類] "
    xSql = xSql & "      ,[接続先IPｱﾄﾞﾚｽ] "
    xSql = xSql & "      ,[接続ﾕｰｻﾞID] "
    xSql = xSql & "      ,[接続ﾊﾟｽﾜｰﾄﾞ] "
    xSql = xSql & "      ,[対象ｻｰﾊﾞﾌｫﾙﾀﾞ] "
    xSql = xSql & "      ,[ﾊﾞｯｸｱｯﾌﾟ処理区分] "
    xSql = xSql & "      ,[転送ﾓｰﾄﾞ] "
    xSql = xSql & "      ,[疎通結果] "
    xSql = xSql & "  FROM [WM_売上ﾃﾞｰﾀ取込疎通] WITH(NOLOCK) "
    xSql = xSql & "  WHERE "
    xSql = xSql & "       [企業CD] = ?  "
    xSql = xSql & "   AND [店舗CD] = ?  "
    xSql = xSql & "   AND [経路CD] = ?  "
    xSql = xSql & "   AND [接続ﾕｰｻﾞID] = ?  "
    xSql = xSql & "   AND [接続ﾊﾟｽﾜｰﾄﾞ] = ?  "
    xSql = xSql & "   AND [対象ｻｰﾊﾞﾌｫﾙﾀﾞ] = ?  "
    xSql = xSql & "   AND [疎通結果] = ?  "
    xSql = xSql & "  ORDER BY "
    xSql = xSql & "   作成日時 DESC"
    
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngKeiroCd, 3, 0)      '経路CD, numeric(3, 0)
    Call xParameterList.AddVarchar(vstrUserID, 50)          '接続ﾕｰｻﾞID, varchar(50)
    Call xParameterList.AddVarchar(vstrPassword, 50)        '接続ﾊﾟｽﾜｰﾄﾞ, varchar(50)
    Call xParameterList.AddVarchar(vstrServerPath, 50)      '対象ｻｰﾊﾞﾌｫﾙﾀﾞ, varchar(50)
    Call xParameterList.AddNumeric(P_CON_SOTSU_RESULTCD_CONNECT, 1, 0)      '疎通結果, numeric(1, 0)

    Set apSotsuWorkBefore = cfSelectArrayData(xSql, xParameterList, "afCheckExistBeforeSotsuOKData(tourokuLoad_meisai.asp)")

    Select Case apSotsuWorkBefore.Code
    Case SQL_SUCCESS
        '疎通情報セット「すでにあり」
        aplngRunSotsu = P_CON_SOTSU_ALREADY
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apSotsuWorkBefore.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afCheckExistBeforeSotsuOKData = True

End Function

Function afDeleteSotsuOldInformation()
'************************************************************************
'*  関数名      : afDeleteSotsuOldInformation
'*  機能概要    : ワークテーブル内のデータ事前削除
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    
    afDeleteSotsuOldInformation = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "DELETE FROM [WM_売上ﾃﾞｰﾀ取込疎通] "
    xSql = xSql & " WHERE "
    xSql = xSql & "       [SESSIONID] = ? "
    xSql = xSql & "   AND [作成日時] = ? "
    xSql = xSql & "   AND [サーバー名] = ? "

    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    
    'DELETE実行
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afDeleteSotsuOldInformation(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afDeleteSotsuOldInformation = True
    Case Else
        'SQL_NG
        afDeleteSotsuOldInformation = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function



Function afInsertSotsuBaseInformation()
'************************************************************************
'*  関数名      : afInsertSotsuBaseInformation()
'*  機能概要    : 疎通基本情報を登録
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    Dim xlngDefaultStatus 
    Dim xstrSetFilePath

    Dim xstrUserID
    Dim xstrPassword
    
    afInsertSotsuBaseInformation = False

    Call csOutputLogDebug("afInsertSotsuBaseInformation(tourokuLoad_meisai.asp)", "疎通初期値INSERT開始", agblnDebugMode)
    
    'INSERTする初期ｽﾃｰﾀｽの設定
    Select Case aplngRunSotsu
        Case P_CON_SOTSU_NEEDNOT
            aplngResultSotsu = P_CON_SOTSU_RESULTCD_NEEDNOT
        Case P_CON_SOTSU_NEED
            aplngResultSotsu = P_CON_SOTSU_RESULTCD_BEFORE
        Case P_CON_SOTSU_ALREADY
            aplngResultSotsu = P_CON_SOTSU_RESULTCD_CONNECT
        Case P_CON_SOTSU_CREATED
            aplngResultSotsu = P_CON_SOTSU_RESULTCD_CONNECT
    End Select

    Call csOutputLogDebug("afInsertSotsuBaseInformation(tourokuLoad_meisai.asp)", "疎通要否確認（0：不要、1：必要、2：すでにあり、3：確定済み）…" & aplngRunSotsu, agblnDebugMode)
    Call csOutputLogDebug("afInsertSotsuBaseInformation(tourokuLoad_meisai.asp)", "疎通結果設定（0：未、1：OK、8：不要）          …" & aplngResultSotsu, agblnDebugMode)

    xstrUserID      = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_LOGINID, 0)
    xstrPassword    = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_PASSWORD, 0)
    xstrSetFilePath = apWorkFuka.RecordTbl(P_CON_IDX_WORKFUKA_FOLDERPATH, 0)

    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_売上ﾃﾞｰﾀ取込疎通]( "
    xSql = xSql & "       [SESSIONID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[経路CD] "
    xSql = xSql & "      ,[経路名称] "
    xSql = xSql & "      ,[PUTGET種類] "
    xSql = xSql & "      ,[通信種類] "
    xSql = xSql & "      ,[接続先IPｱﾄﾞﾚｽ] "
    xSql = xSql & "      ,[接続ﾕｰｻﾞID] "
    xSql = xSql & "      ,[接続ﾊﾟｽﾜｰﾄﾞ] "
    xSql = xSql & "      ,[対象ｻｰﾊﾞﾌｫﾙﾀﾞ] "
    xSql = xSql & "      ,[ﾊﾞｯｸｱｯﾌﾟ処理区分] "
    xSql = xSql & "      ,[転送ﾓｰﾄﾞ] "
    xSql = xSql & "      ,[疎通結果] "
    xSql = xSql & ") "
    xSql = xSql & "VALUES ("
    xSql = xSql & "   ? " 'SessionID
    Call xParameterList.AddVarchar(apstrSessionId     , 20)
    xSql = xSql & " , ? " '作成日時
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19)
    xSql = xSql & " , ? " 'サーバー名
    Call xParameterList.AddVarchar(apstrServerName    , 20)
    xSql = xSql & " , ? " '企業CD
    Call xParameterList.AddNumeric(aplngKigyoCd       , 8, 0)
    If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_CONFIG, 0)) = P_CON_CONFIG_BY_KIGYO Then
        xSql = xSql & " , ? " '店舗CD
        Call xParameterList.AddNumeric(0, 4, 0)
    Else
        xSql = xSql & " , ? " '店舗CD
        Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)
    End If
    xSql = xSql & " , ? " '経路CD
    Call xParameterList.AddNumeric(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_KEIROCD      , 0), 3, 0)
    xSql = xSql & " , ? " '経路名称
    Call xParameterList.AddVarchar(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_KEIRONAME    , 0), 50)
    xSql = xSql & " , ? " 'PUTGET種類
    Call xParameterList.AddNumeric(P_CON_PUTGETTYPE_GET, 1, 0)
    xSql = xSql & " , ? " '通信種類
    Call xParameterList.AddNumeric(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_TSUSHIN      , 0), 1, 0)
    xSql = xSql & " , ? " '接続先IPｱﾄﾞﾚｽ
    Call xParameterList.AddVarchar(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_IPADDRESS    , 0), 50)
    xSql = xSql & " , ? " '接続ﾕｰｻﾞID
    Call xParameterList.AddVarchar(xstrUserID, 50)
    xSql = xSql & " , ? " '接続ﾊﾟｽﾜｰﾄﾞ
    Call xParameterList.AddVarchar(xstrPassword, 50)
    xSql = xSql & " , ? " '対象ｻｰﾊﾞﾌｫﾙﾀﾞ
    Call xParameterList.AddVarchar(xstrSetFilePath, 100)
    xSql = xSql & " , ? " 'ﾊﾞｯｸｱｯﾌﾟ処理区分
    Call xParameterList.AddNumeric(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_BACKUPTYPE   , 0), 1, 0)
    xSql = xSql & " , ? " '転送ﾓｰﾄﾞ
    Call xParameterList.AddNumeric(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_ASCIIBINARY  , 0), 1, 0)
    xSql = xSql & " , ? " '疎通結果
    Call xParameterList.AddNumeric(aplngResultSotsu, 1, 0)
    xSql = xSql & " )" 


    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertSotsuBaseInformation(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertSotsuBaseInformation = True
    Case Else
        'SQL_NG
        afInsertSotsuBaseInformation = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function


Function afGetSotsuResult()
'************************************************************************
'*  関数名      : afGetSotsuResult()
'*  機能概要    : 疎通結果を取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetSotsuResult = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT  "
    xSql = xSql & "       [SESSIONID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[経路CD] "
    xSql = xSql & "      ,[経路名称] "
    xSql = xSql & "      ,[PUTGET種類] "
    xSql = xSql & "      ,[通信種類] "
    xSql = xSql & "      ,[接続先IPｱﾄﾞﾚｽ] "
    xSql = xSql & "      ,[接続ﾕｰｻﾞID] "
    xSql = xSql & "      ,[接続ﾊﾟｽﾜｰﾄﾞ] "
    xSql = xSql & "      ,[対象ｻｰﾊﾞﾌｫﾙﾀﾞ] "
    xSql = xSql & "      ,[ﾊﾞｯｸｱｯﾌﾟ処理区分] "
    xSql = xSql & "      ,[転送ﾓｰﾄﾞ] "
    xSql = xSql & "      ,[疎通結果] "
    xSql = xSql & "  FROM [WM_売上ﾃﾞｰﾀ取込疎通] WITH(NOLOCK) "
    xSql = xSql & "  WHERE "
    xSql = xSql & "       [SESSIONID] = ?  "
    xSql = xSql & "   AND [作成日時] = ?  "
    xSql = xSql & "   AND [サーバー名] = ?  "
    xSql = xSql & "   AND [企業CD] = ?  "
    xSql = xSql & "   AND [店舗CD] = ?  "
    xSql = xSql & "   AND [経路CD] = ?  "
    
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngKeiroCd, 3, 0)      '経路CD, numeric(3, 0)

    Set apSotsuWork = cfSelectArrayData(xSql, xParameterList, "afGetSotsuResult(tourokuLoad_meisai.asp)")
    Select Case apSotsuWork.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apSotsuWork.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetSotsuResult = True

End Function


Function afGetSotsuResult_ByKigyo()
'************************************************************************
'*  関数名      : afGetSotsuResult_ByKigyo()
'*  機能概要    : 疎通結果を取得（企業単位）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetSotsuResult_ByKigyo = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT  "
    xSql = xSql & "       [SESSIONID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[経路CD] "
    xSql = xSql & "      ,[経路名称] "
    xSql = xSql & "      ,[PUTGET種類] "
    xSql = xSql & "      ,[通信種類] "
    xSql = xSql & "      ,[接続先IPｱﾄﾞﾚｽ] "
    xSql = xSql & "      ,[接続ﾕｰｻﾞID] "
    xSql = xSql & "      ,[接続ﾊﾟｽﾜｰﾄﾞ] "
    xSql = xSql & "      ,[対象ｻｰﾊﾞﾌｫﾙﾀﾞ] "
    xSql = xSql & "      ,[ﾊﾞｯｸｱｯﾌﾟ処理区分] "
    xSql = xSql & "      ,[転送ﾓｰﾄﾞ] "
    xSql = xSql & "      ,[疎通結果] "
    xSql = xSql & "  FROM [WM_売上ﾃﾞｰﾀ取込疎通] WITH(NOLOCK) "
    xSql = xSql & "  WHERE "
    xSql = xSql & "       [SESSIONID] = ?  "
    xSql = xSql & "   AND [作成日時] = ?  "
    xSql = xSql & "   AND [サーバー名] = ?  "
    xSql = xSql & "   AND [企業CD] = ?  "
    xSql = xSql & "   AND [店舗CD] = 0  "
    xSql = xSql & "   AND [経路CD] = ?  "
    
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngKeiroCd, 3, 0)      '経路CD, numeric(3, 0)

    Set apSotsuWork = cfSelectArrayData(xSql, xParameterList, "afGetSotsuResult_ByKigyo(tourokuLoad_meisai.asp)")
    Select Case apSotsuWork.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apSotsuWork.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetSotsuResult_ByKigyo = True

End Function


Sub asSetSotsuResult()
'************************************************************************
'*  関数名      : asSetSotsuResult()
'*  機能概要    : 疎通結果設定
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    If apSotsuWork.RecordCnt <> 0 Then
        aplngSotsuResultCd = cLng(apSotsuWork.RecordTbl(P_CON_IDX_WORKSOTSU_RESULT, 0))
        Select Case aplngSotsuResultCd 
            Case P_CON_SOTSU_RESULTCD_BEFORE
                apstrSotsuResultName = P_CON_SOTSU_RESULTNAME_BEFORE
            Case P_CON_SOTSU_RESULTCD_CONNECT
                apstrSotsuResultName = P_CON_SOTSU_RESULTNAME_CONNECT
            Case P_CON_SOTSU_RESULTCD_NEEDNOT
                apstrSotsuResultName = P_CON_SOTSU_RESULTNAME_NEEDNOT
            Case P_CON_SOTSU_RESULTCD_ERROR
                apstrSotsuResultName = P_CON_SOTSU_RESULTNAME_ERROR
            Case Else
                apstrSotsuResultName = ""
        End Select
    Else
        apstrSotsuResultName = ""
    End If
End Sub


Sub asSetSotsuStatus_BeforeSotsu()
'************************************************************************
'*  関数名      : asSetSotsuStatus_BeforeSotsu()
'*  機能概要    : 疎通状態取得（更新データの疎通実施前用）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    If Not afGetSelectedKeiro() Then
        '経路情報が取れない場合は終了
        Exit Sub
    End If

    If apSelectedKeiro.RecordCnt = 0 Then
        '経路情報がない場合は終了
        Exit Sub
    End If

    Select Case cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_PUTGET, 0)) 
        Case P_CON_PUTGETTYPE_PUT
            'PUTの場合は疎通不要
            aplngSotsuResultCd = P_CON_SOTSU_RESULTCD_NEEDNOT
            apstrSotsuResultName = P_CON_SOTSU_RESULTNAME_NEEDNOT
        Case P_CON_PUTGETTYPE_GET
            If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_CONFIG, 0)) = P_CON_CONFIG_BY_TENPO Then
                '店舗単位の場合、全店設定は「疎通不要」
                If aplngTenpoCd = 0 Then
                    aplngSotsuResultCd = P_CON_SOTSU_RESULTCD_NEEDNOT
                    apstrSotsuResultName = P_CON_SOTSU_RESULTNAME_NEEDNOT
                    Exit Sub
                End If

                'GETの場合は、設定状態を見に行く
                Select Case cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_TSUSHIN, 0)) 
                    Case P_CON_TSUSHIN_FTP
                        If afGetMasterFtpKanri() Then
                            aplngSotsuResultCd = P_CON_SOTSU_RESULTCD_CONNECT
                            apstrSotsuResultName = P_CON_SOTSU_RESULTNAME_CONNECT
                        Else
                            aplngSotsuResultCd = P_CON_SOTSU_RESULTCD_ERROR
                            apstrSotsuResultName = P_CON_SOTSU_RESULTNAME_ERROR
                        End If
                    Case P_CON_TSUSHIN_AIRTRIQ
                        If afGetMasterAirTriqKanri() Then
                            aplngSotsuResultCd = P_CON_SOTSU_RESULTCD_CONNECT
                            apstrSotsuResultName = P_CON_SOTSU_RESULTNAME_CONNECT
                        Else
                            aplngSotsuResultCd = P_CON_SOTSU_RESULTCD_ERROR
                            apstrSotsuResultName = P_CON_SOTSU_RESULTNAME_ERROR
                        End If
                End Select
            ElseIf cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_CONFIG, 0)) = P_CON_CONFIG_BY_KIGYO Then
                Select Case cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_TSUSHIN, 0)) 
                    Case P_CON_TSUSHIN_FTP
                        If afGetMasterFtpKanri_ByKigyo() Then
                            aplngSotsuResultCd = P_CON_SOTSU_RESULTCD_CONNECT
                            apstrSotsuResultName = P_CON_SOTSU_RESULTNAME_CONNECT
                        Else
                            aplngSotsuResultCd = P_CON_SOTSU_RESULTCD_ERROR
                            apstrSotsuResultName = P_CON_SOTSU_RESULTNAME_ERROR
                        End If
                End Select
            ElseIf cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_CONFIG, 0)) = P_CON_CONFIG_NOT_SET Then
                'NOT_SETも疎通不要
                aplngSotsuResultCd = P_CON_SOTSU_RESULTCD_NEEDNOT
                apstrSotsuResultName = P_CON_SOTSU_RESULTNAME_NEEDNOT
            End If
    End Select

End Sub


Function afGetMasterFtpKanri()
'************************************************************************
'*  関数名      : afGetMasterFtpKanri()
'*  機能概要    : FTP疎通確立データ有無取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afGetMasterFtpKanri = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  TOP 1 "
    xSql = xSql & "  企業CD "
    xSql = xSql & "  ,店舗CD "
    xSql = xSql & "FROM MNT_FTP接続管理 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  企業CD = ? "
    xSql = xSql & "  AND 店舗CD = ? "
    xSql = xSql & "  AND 経路CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngKeiroCd, 2, 0)      '経路CD, numeric(2, 0)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetMasterFtpKanri(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afGetMasterFtpKanri = True
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apSotsuWork.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function

Function afGetMasterFtpKanri_ByKigyo()
'************************************************************************
'*  関数名      : afGetMasterFtpKanri_ByKigyo()
'*  機能概要    : FTP疎通確立データ有無取得（企業単位）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afGetMasterFtpKanri_ByKigyo = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  TOP 1 "
    xSql = xSql & "  企業CD "
    xSql = xSql & "  ,店舗CD "
    xSql = xSql & "FROM MNT_FTP接続管理 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  企業CD = ? "
    xSql = xSql & "  AND 店舗CD = ? "
    xSql = xSql & "  AND 経路CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(0, 4, 0)                 '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngKeiroCd, 2, 0)      '経路CD, numeric(2, 0)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetMasterFtpKanri_ByKigyo(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afGetMasterFtpKanri_ByKigyo = True
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apSotsuWork.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
    
End Function



Function afGetMasterAirTriqKanri()
'************************************************************************
'*  関数名      : afGetMasterAirTriqKanri()
'*  機能概要    : AirTriq疎通確立データ有無取得
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult

    afGetMasterAirTriqKanri = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT "
    xSql = xSql & "  TOP 1 "
    xSql = xSql & "  企業CD "
    xSql = xSql & "  ,店舗CD "
    xSql = xSql & "FROM Z_AirTriq管理対象 WITH(NOLOCK) "
    xSql = xSql & "WHERE "
    xSql = xSql & "  企業CD = ? "
    xSql = xSql & "  AND 店舗CD = ? "
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)

    Set xDBResult = cfSelectArrayData(xSql, xParameterList, "afGetMasterAirTriqKanri(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afGetMasterAirTriqKanri = True
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apSotsuWork.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing
End Function


Sub asMakeUriageNebikiWork()
'************************************************************************
'*  関数名      : asMakeUriageNebikiWork()
'*  機能概要    : 売上区分、値引区分のワーク作成判定
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    If cLng(apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_URIAGERENKEI, 0)) <> 0 Then
        '売上区分作成要の場合   
        If aplngPosType = aplngPosType_Old Or aplngTenpoCd = 0 Then
            'POS種別が更新されていない場合　または　全店設定の場合、MASTER→WORKでWORKを作成
            Call csOutputLogDebug("asMakeUriageNebikiWork(tourokuLoad_meisai.asp)", "売上区分ﾏｽﾀからワークを作成：POS種別…" & aplngPosType_Old, agblnDebugMode)
            If Not afInsertWorkUriageKubun_FromMaster() Then
                Exit Sub
            End If
            If Not afInsertWorkUriageKubun2_FromMaster() Then
                Exit Sub
            End If
            If cLng(apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_URIAGERENKEI, 0)) = 2 Then
                If Not afInsertWorkUriageKubunRenkei_FromMaster() Then
                    Exit Sub
                End If
            End If
        Else
            'POS種別が更新されている場合は、売上区分は新たに作るので、WORKは不要（画面７で行追加で作っていく）
        End If
    End If

    If cLng(apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_NEBIKIRENKEI, 0)) <> 0 Then
        '値引区分作成要の場合   
        If aplngPosType = aplngPosType_Old Or aplngTenpoCd = 0 Then
            'POS種別が更新されていない場合　または　全店設定の場合、MASTER→WORKでWORKを作成
            Call csOutputLogDebug("asMakeUriageNebikiWork(tourokuLoad_meisai.asp)", "値引区分ﾏｽﾀからワークを作成：POS種別…" & aplngPosType_Old, agblnDebugMode)
            If Not afInsertWorkNebikiKubun_FromMaster() Then
                Exit Sub
            End If
            If Not afInsertWorkNebikiKubun2_FromMaster() Then
                Exit Sub
            End If
            If cLng(apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_NEBIKIRENKEI, 0)) = 2 Then
                If Not afInsertWorkNebikiKubunRenkei_FromMaster() Then
                    Exit Sub
                End If
            End If
        Else
            'POS種別が更新されている場合は、値引区分は新たに作るので、WORKは不要（画面８で行追加で作っていく）
        End If
            
    End If

End Sub


Function afInsertWorkUriageKubun_FromMaster()
'************************************************************************
'*  関数名      : afInsertWorkUriageKubun_FromMaster()
'*  機能概要    : WM_売上区分をM_売上区分から作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWorkUriageKubun_FromMaster = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_売上区分]( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[売上区分CD] "
    xSql = xSql & "      ,[売上区分] "
    xSql = xSql & "      ,[支払項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       ? AS SessionID"
    xSql = xSql & "      ,? AS 作成日時"
    xSql = xSql & "      ,? AS サーバー名"
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[売上区分CD] "
    xSql = xSql & "      ,[売上区分] "
    xSql = xSql & "      ,[支払項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & "  FROM [M_売上区分] WITH(NOLOCK) "
    xSql = xSql & " WHERE  "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkUriageKubun_FromMaster(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkUriageKubun_FromMaster = True
    Case Else
        'SQL_NG
        afInsertWorkUriageKubun_FromMaster = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function


Function afInsertWorkUriageKubun2_FromMaster()
'************************************************************************
'*  関数名      : afInsertWorkUriageKubun2_FromMaster()
'*  機能概要    : WM_売上区分2をM_売上区分2から作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWorkUriageKubun2_FromMaster = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_売上区分2]( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[売上区分CD] "
    xSql = xSql & "      ,[売上区分] "
    xSql = xSql & "      ,[支払項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       ? AS SessionID"
    xSql = xSql & "      ,? AS 作成日時"
    xSql = xSql & "      ,? AS サーバー名"
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[売上区分CD] "
    xSql = xSql & "      ,[売上区分] "
    xSql = xSql & "      ,[支払項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & "  FROM [M_売上区分2] WITH(NOLOCK) "
    xSql = xSql & " WHERE  "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkUriageKubun2_FromMaster(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkUriageKubun2_FromMaster = True
    Case Else
        'SQL_NG
        afInsertWorkUriageKubun2_FromMaster = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function

Function afInsertWorkUriageKubunRenkei_FromMaster()
'************************************************************************
'*  関数名      : afInsertWorkUriageKubunRenkei_FromMaster()
'*  機能概要    : WM_売上区分連携をM_売上区分連携から作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWorkUriageKubunRenkei_FromMaster = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_売上区分連携]( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[売上区分CD] "
    xSql = xSql & "      ,[POS種別] "
    xSql = xSql & "      ,[外部システム売上コード] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       ? AS SessionID "
    xSql = xSql & "      ,? AS 作成日時 "
    xSql = xSql & "      ,? AS サーバー名 "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[売上区分CD] "
    xSql = xSql & "      ,[POS種別] "
    xSql = xSql & "      ,[外部システム売上コード] "
    xSql = xSql & "  FROM [M_売上区分連携] WITH(NOLOCK) "
    xSql = xSql & " WHERE  "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkUriageKubunRenkei_FromMaster(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkUriageKubunRenkei_FromMaster = True
    Case Else
        'SQL_NG
        afInsertWorkUriageKubunRenkei_FromMaster = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function


Function afInsertWorkNebikiKubun_FromMaster()
'************************************************************************
'*  関数名      : afInsertWorkNebikiKubun_FromMaster()
'*  機能概要    : WM_売上区分をM_売上区分から作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWorkNebikiKubun_FromMaster = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_値引区分]( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[値引区分CD] "
    xSql = xSql & "      ,[値引区分] "
    xSql = xSql & "      ,[項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       ? AS SessionID"
    xSql = xSql & "      ,? AS 作成日時"
    xSql = xSql & "      ,? AS サーバー名"
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[値引区分CD] "
    xSql = xSql & "      ,[値引区分] "
    xSql = xSql & "      ,[項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & "  FROM [M_値引区分] WITH(NOLOCK) "
    xSql = xSql & " WHERE  "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkNebikiKubun_FromMaster(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkNebikiKubun_FromMaster = True
    Case Else
        'SQL_NG
        afInsertWorkNebikiKubun_FromMaster = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function

Function afInsertWorkNebikiKubun2_FromMaster()
'************************************************************************
'*  関数名      : afInsertWorkNebikiKubun2_FromMaster()
'*  機能概要    : WM_売上区分2をM_売上区分2から作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWorkNebikiKubun2_FromMaster = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_値引区分2]( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[値引区分CD] "
    xSql = xSql & "      ,[値引区分] "
    xSql = xSql & "      ,[項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       ? AS SessionID"
    xSql = xSql & "      ,? AS 作成日時"
    xSql = xSql & "      ,? AS サーバー名"
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[値引区分CD] "
    xSql = xSql & "      ,[値引区分] "
    xSql = xSql & "      ,[項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & "  FROM [M_値引区分2] WITH(NOLOCK) "
    xSql = xSql & " WHERE  "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkNebikiKubun2_FromMaster(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkNebikiKubun2_FromMaster = True
    Case Else
        'SQL_NG
        afInsertWorkNebikiKubun2_FromMaster = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function

Function afInsertWorkNebikiKubunRenkei_FromMaster()
'************************************************************************
'*  関数名      : afInsertWorkNebikiKubunRenkei_FromMaster()
'*  機能概要    : WM_値引区分連携をM_値引区分連携から作成する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xArray
    Dim xIdx
    
    afInsertWorkNebikiKubunRenkei_FromMaster = False
    
    Set xParameterList = New ParameterList
    'SQL文
    xSql = ""
    xSql = xSql & "INSERT INTO [WM_値引区分連携]( "
    xSql = xSql & "       [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[値引区分CD] "
    xSql = xSql & "      ,[外部システム値引コード] "
    xSql = xSql & ") "
    xSql = xSql & "SELECT  "
    xSql = xSql & "       ? AS SessionID "
    xSql = xSql & "      ,? AS 作成日時 "
    xSql = xSql & "      ,? AS サーバー名 "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[値引区分CD] "
    xSql = xSql & "      ,[外部システム値引コード] "
    xSql = xSql & "  FROM [M_値引区分連携] WITH(NOLOCK) "
    xSql = xSql & " WHERE  "
    xSql = xSql & "       [企業CD] = ? "
    xSql = xSql & "   AND [店舗CD] = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    
    Set xDBResult = cfExecuteSql(xSql, xParameterList, "afInsertWorkNebikiKubunRenkei_FromMaster(tourokuLoad_meisai.asp)")
    Select Case xDBResult.Code
    Case SQL_SUCCESS
        afInsertWorkNebikiKubunRenkei_FromMaster = True
    Case Else
        'SQL_NG
        afInsertWorkNebikiKubunRenkei_FromMaster = False
        If xDBResult.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
    End Select
    Set xParameterList = Nothing

End Function

Function afGetUriageKubunAndRenkei()
'************************************************************************
'*  関数名      : afGetUriageKubunAndRenkei()
'*  機能概要    : 売上区分と売上区分連携の情報を一括取得する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 19.10.31 No.18_051 売上データ取込設定（売上区分設定）に売上区分「現金」を項目追加 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetUriageKubunAndRenkei = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT TBL_UNION.[SessionID] "
    xSql = xSql & "      ,TBL_UNION.[作成日時] "
    xSql = xSql & "      ,TBL_UNION.[サーバー名] "
    xSql = xSql & "      ,TBL_UNION.[企業CD] "
    xSql = xSql & "      ,TBL_UNION.[店舗CD] "
    xSql = xSql & "      ,TBL_UNION.[売上区分CD] "
    xSql = xSql & "      ,TBL_UNION.[売上区分] "
    xSql = xSql & "      ,TBL_UNION.[支払項目名] "
    xSql = xSql & "      ,TBL_UNION.[POS区分] "
    xSql = xSql & "      ,TBL_UNION.[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,TBL_UNION.[優先順位] "
    xSql = xSql & "      ,ISNULL(TBL_連携.[外部システム売上コード], '') AS 外部システム売上コード "
    xSql = xSql & "      ,TBL_UNION.[取得元] "
    xSql = xSql & "      ,TBL_UNION.[編集可ﾌﾗｸﾞ] "
    xSql = xSql & "FROM ( "
    xSql = xSql & "  SELECT "
    xSql = xSql & "    ? AS [SessionID] "
    xSql = xSql & "    , ? AS [作成日時] "
    xSql = xSql & "    , ? AS [サーバー名] "
    xSql = xSql & "    , ? AS [企業CD] "
    xSql = xSql & "    , ? AS [店舗CD] "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "    , 区分CD AS [売上区分CD] "
    xSql = xSql & "    , 区分 AS [売上区分] "               '区分を設定
    xSql = xSql & "    , 名称 AS [支払項目名] "
    xSql = xSql & "    , 0 AS [POS区分] "
    xSql = xSql & "    , 0 AS [ﾁｹｯﾄCD] "
    xSql = xSql & "    , 99 AS [優先順位] "
    xSql = xSql & "    , 1 AS [取得元] "
    xSql = xSql & "    , [編集可ﾌﾗｸﾞ] "
    xSql = xSql & "  FROM MNT_売上ﾃﾞｰﾀ取込売上値引固定名称 WITH(NOLOCK) "
    xSql = xSql & "  WHERE "
    xSql = xSql & "    POS種別 = ? "
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    xSql = xSql & "    AND 売上値引種類 = 0 "               '売上値引種類：0（売上）
    If aplngTenpoCd = 0 AND aplngPosType <> P_CON_POSTYPE_OKAGE Then
        '全店設定の場合は「編集可」のもののみ表示
        xSql = xSql & "    AND 編集可ﾌﾗｸﾞ = 1 "
    End If
    If aplngNewOrUpdMode = P_CON_DISPLAY_MODE_NEW And aplngUriageDispCount = 1 Then
        '新規で初回の場合は、編集可ﾌﾗｸﾞは考慮しない（全件表示）
    Else
        '新規でない、または初回でない場合は編集不可（固定値）のみ表示
        xSql = xSql & "    AND 編集可ﾌﾗｸﾞ <> 1 "
    End If
    xSql = xSql & "  UNION ALL "
    xSql = xSql & "  SELECT [SessionID] "
    xSql = xSql & "        ,[作成日時] "
    xSql = xSql & "        ,[サーバー名] "
    xSql = xSql & "        ,[企業CD] "
    xSql = xSql & "        ,[店舗CD] "
    xSql = xSql & "        ,[売上区分CD] "
    xSql = xSql & "        ,[売上区分] "
    xSql = xSql & "        ,[支払項目名] "
    xSql = xSql & "        ,[POS区分] "
    xSql = xSql & "        ,[ﾁｹｯﾄCD] "
    xSql = xSql & "        ,[優先順位] "
    xSql = xSql & "        ,2 AS [取得元] "
    xSql = xSql & "        ,1 AS [編集可ﾌﾗｸﾞ] "
    xSql = xSql & "    FROM [WM_売上区分] WITH(NOLOCK) "
    xSql = xSql & "    WHERE "
    xSql = xSql & "        [SessionID] = ? "
    xSql = xSql & "    AND [作成日時]  = ? "
    xSql = xSql & "    AND [サーバー名]  = ? "
    xSql = xSql & "    AND [企業CD]    = ? "
    xSql = xSql & "    AND [店舗CD]    = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "  UNION ALL "
    xSql = xSql & "  SELECT [SessionID] "
    xSql = xSql & "        ,[作成日時] "
    xSql = xSql & "        ,[サーバー名] "
    xSql = xSql & "        ,[企業CD] "
    xSql = xSql & "        ,[店舗CD] "
    xSql = xSql & "        ,[売上区分CD] "
    xSql = xSql & "        ,[売上区分] "
    xSql = xSql & "        ,[支払項目名] "
    xSql = xSql & "        ,[POS区分] "
    xSql = xSql & "        ,[ﾁｹｯﾄCD] "
    xSql = xSql & "        ,[優先順位] "
    xSql = xSql & "        ,2 AS [取得元] "
    xSql = xSql & "        ,1 AS [編集可ﾌﾗｸﾞ] "
    xSql = xSql & "    FROM [WM_売上区分2] WITH(NOLOCK) "
    xSql = xSql & "    WHERE "
    xSql = xSql & "        [SessionID] = ? "
    xSql = xSql & "    AND [作成日時]  = ? "
    xSql = xSql & "    AND [サーバー名]  = ? "
    xSql = xSql & "    AND [企業CD]    = ? "
    xSql = xSql & "    AND [店舗CD]    = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & ") TBL_UNION "
    xSql = xSql & "  LEFT JOIN WM_売上区分連携 TBL_連携 WITH(NOLOCK) "
    xSql = xSql & "  ON   TBL_UNION.SessionID  = TBL_連携.SessionID "
    xSql = xSql & "  AND  TBL_UNION.作成日時   = TBL_連携.作成日時  "
    xSql = xSql & "  AND  TBL_UNION.サーバー名 = TBL_連携.サーバー名 "
    xSql = xSql & "  AND  TBL_UNION.企業CD     = TBL_連携.企業CD    "
    xSql = xSql & "  AND  TBL_UNION.店舗CD     = TBL_連携.店舗CD    "
    xSql = xSql & "  AND  TBL_UNION.売上区分CD = TBL_連携.売上区分CD "
    xSql = xSql & "  ORDER BY TBL_UNION.[売上区分CD] ASC, TBL_UNION.[編集可ﾌﾗｸﾞ], TBL_UNION.[取得元] DESC "
    Set apWorkUriageKubun = cfSelectArrayData(xSql, xParameterList, "afGetUriageKubunAndRenkei(tourokuLoad_meisai.asp)")
    Select Case apWorkUriageKubun.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apWorkUriageKubun.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetUriageKubunAndRenkei = True

End Function

Function afGetNebikiKubunAndRenkei()
'************************************************************************
'*  関数名      : afGetNebikiKubunAndRenkei()
'*  機能概要    : 値引区分と値引区分連携の情報を一括取得する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    afGetNebikiKubunAndRenkei = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT TBL_UNION.[SessionID] "
    xSql = xSql & "      ,TBL_UNION.[作成日時] "
    xSql = xSql & "      ,TBL_UNION.[サーバー名] "
    xSql = xSql & "      ,TBL_UNION.[企業CD] "
    xSql = xSql & "      ,TBL_UNION.[店舗CD] "
    xSql = xSql & "      ,TBL_UNION.[値引区分CD] "
    xSql = xSql & "      ,TBL_UNION.[値引区分] "
    xSql = xSql & "      ,TBL_UNION.[項目名] "
    xSql = xSql & "      ,TBL_UNION.[POS区分] "
    xSql = xSql & "      ,TBL_UNION.[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,TBL_UNION.[優先順位] "
    xSql = xSql & "      ,ISNULL(TBL_連携.[外部システム値引コード], '') AS 外部システム値引コード "
    xSql = xSql & "      ,TBL_UNION.[取得元] "
    xSql = xSql & "      ,TBL_UNION.[編集可ﾌﾗｸﾞ] "
    xSql = xSql & "FROM ( "
    xSql = xSql & "  SELECT "
    xSql = xSql & "    ? AS [SessionID] "
    xSql = xSql & "    , ? AS [作成日時] "
    xSql = xSql & "    , ? AS [サーバー名] "
    xSql = xSql & "    , ? AS [企業CD] "
    xSql = xSql & "    , ? AS [店舗CD] "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "    , 区分CD AS [値引区分CD] "
    xSql = xSql & "    , 区分 AS [値引区分] "               '区分を設定
    xSql = xSql & "    , 名称 AS [項目名] "
    xSql = xSql & "    , 0 AS [POS区分] "
    xSql = xSql & "    , 0 AS [ﾁｹｯﾄCD] "
    xSql = xSql & "    , 99 AS [優先順位] "
    xSql = xSql & "    , 1 AS [取得元] "
    xSql = xSql & "    , [編集可ﾌﾗｸﾞ] "
    xSql = xSql & "  FROM MNT_売上ﾃﾞｰﾀ取込売上値引固定名称 WITH(NOLOCK) "
    xSql = xSql & "  WHERE "
    xSql = xSql & "    POS種別 = ? "
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    xSql = xSql & "    AND 売上値引種類 = 1 "               '売上値引種類：1（値引）
    If aplngTenpoCd = 0 Then
        '全店設定の場合は「編集可」のもののみ表示
        xSql = xSql & "    AND 編集可ﾌﾗｸﾞ = 1 "
    End If
    If aplngNewOrUpdMode = P_CON_DISPLAY_MODE_NEW And aplngNebikiDispCount = 1 Then
        '新規で初回のみ、編集可ﾌﾗｸﾞは見ずに全表示
    Else
        '新規でない、または初回でない場合は編集不可（固定値）のみ表示
        xSql = xSql & "    AND 編集可ﾌﾗｸﾞ <> 1 "
    End If
    xSql = xSql & "  UNION ALL "
    xSql = xSql & "  SELECT [SessionID] "
    xSql = xSql & "        ,[作成日時] "
    xSql = xSql & "        ,[サーバー名] "
    xSql = xSql & "        ,[企業CD] "
    xSql = xSql & "        ,[店舗CD] "
    xSql = xSql & "        ,[値引区分CD] "
    xSql = xSql & "        ,[値引区分] "
    xSql = xSql & "        ,[項目名] "
    xSql = xSql & "        ,[POS区分] "
    xSql = xSql & "        ,[ﾁｹｯﾄCD] "
    xSql = xSql & "        ,[優先順位] "
    xSql = xSql & "        ,2 AS [取得元] "
    xSql = xSql & "        ,1 AS [編集可ﾌﾗｸﾞ] "
    xSql = xSql & "    FROM [WM_値引区分] "
    xSql = xSql & "    WHERE "
    xSql = xSql & "        [SessionID] = ? "
    xSql = xSql & "    AND [作成日時]  = ? "
    xSql = xSql & "    AND [サーバー名]  = ? "
    xSql = xSql & "    AND [企業CD]    = ? "
    xSql = xSql & "    AND [店舗CD]    = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "  UNION ALL "
    xSql = xSql & "  SELECT [SessionID] "
    xSql = xSql & "        ,[作成日時] "
    xSql = xSql & "        ,[サーバー名] "
    xSql = xSql & "        ,[企業CD] "
    xSql = xSql & "        ,[店舗CD] "
    xSql = xSql & "        ,[値引区分CD] "
    xSql = xSql & "        ,[値引区分] "
    xSql = xSql & "        ,[項目名] "
    xSql = xSql & "        ,[POS区分] "
    xSql = xSql & "        ,[ﾁｹｯﾄCD] "
    xSql = xSql & "        ,[優先順位] "
    xSql = xSql & "        ,2 AS [取得元] "
    xSql = xSql & "        ,1 AS [編集可ﾌﾗｸﾞ] "
    xSql = xSql & "    FROM [WM_値引区分2] "
    xSql = xSql & "    WHERE "
    xSql = xSql & "        [SessionID] = ? "
    xSql = xSql & "    AND [作成日時]  = ? "
    xSql = xSql & "    AND [サーバー名]  = ? "
    xSql = xSql & "    AND [企業CD]    = ? "
    xSql = xSql & "    AND [店舗CD]    = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & ") TBL_UNION "
    xSql = xSql & "  LEFT JOIN WM_値引区分連携 TBL_連携 WITH(NOLOCK) "
    xSql = xSql & "  ON   TBL_UNION.SessionID  = TBL_連携.SessionID "
    xSql = xSql & "  AND  TBL_UNION.作成日時   = TBL_連携.作成日時  "
    xSql = xSql & "  AND  TBL_UNION.サーバー名 = TBL_連携.サーバー名 "
    xSql = xSql & "  AND  TBL_UNION.企業CD     = TBL_連携.企業CD    "
    xSql = xSql & "  AND  TBL_UNION.店舗CD     = TBL_連携.店舗CD    "
    xSql = xSql & "  AND  TBL_UNION.値引区分CD = TBL_連携.値引区分CD "
    xSql = xSql & "  ORDER BY TBL_UNION.[値引区分CD] ASC, TBL_UNION.[取得元] DESC "

    Set apWorkNebikiKubun = cfSelectArrayData(xSql, xParameterList, "afGetNebikiKubunAndRenkei(tourokuLoad_meisai.asp)")

    Select Case apWorkNebikiKubun.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apWorkNebikiKubun.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    afGetNebikiKubunAndRenkei = True

End Function


Function afGetUriageKubunInformation()
'************************************************************************
'*  関数名      : afGetUriageKubunInformation()
'*  機能概要    : 売上区分の情報を取得する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    Call csOutputLogDebug("afGetUriageKubunInformation(tourokuLoad_meisai.asp)", "afGetUriageKubunInformation Start", agblnDebugMode)
    
    afGetUriageKubunInformation = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT * FROM ( "
    xSql = xSql & "SELECT [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[売上区分CD] "
    xSql = xSql & "      ,[売上区分] "
    xSql = xSql & "      ,[支払項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & "  FROM [WM_売上区分] WITH(NOLOCK) "
    xSql = xSql & "  WHERE "
    xSql = xSql & "      [SessionID] = ? "
    xSql = xSql & "  AND [作成日時]  = ? "
    xSql = xSql & "  AND [サーバー名]  = ? "
    xSql = xSql & "  AND [企業CD]    = ? "
    xSql = xSql & "  AND [店舗CD]    = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "UNION ALL "
    xSql = xSql & "SELECT [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[売上区分CD] "
    xSql = xSql & "      ,[売上区分] "
    xSql = xSql & "      ,[支払項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & "  FROM [WM_売上区分2] WITH(NOLOCK) "
    xSql = xSql & "  WHERE "
    xSql = xSql & "      [SessionID] = ? "
    xSql = xSql & "  AND [作成日時]  = ? "
    xSql = xSql & "  AND [サーバー名]  = ? "
    xSql = xSql & "  AND [企業CD]    = ? "
    xSql = xSql & "  AND [店舗CD]    = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "  ) TBL_UNION "
    xSql = xSql & "  ORDER BY [売上区分CD] "
    Call csOutputLogDebug("afGetUriageKubunInformation(tourokuLoad_meisai.asp)", "xSql = " & xSql, agblnDebugMode)
    
    Set apWorkUriageKubun = cfSelectArrayData(xSql, xParameterList, "afGetUriageKubunInformation(tourokuLoad_meisai.asp)")

    Select Case apWorkUriageKubun.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apWorkUriageKubun.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    Call csOutputLogDebug("afGetUriageKubunInformation(tourokuLoad_meisai.asp)", "afGetUriageKubunInformation End code = " & aplngResultCode, agblnDebugMode)
    afGetUriageKubunInformation = True


End Function

Function afGetUriageRenkeiInformation()
'************************************************************************
'*  関数名      : afGetUriageRenkeiInformation()
'*  機能概要    : 売上区分の情報を取得する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    Call csOutputLogDebug("afGetUriageRenkeiInformation(tourokuLoad_meisai.asp)", "afGetUriageRenkeiInformation Start", agblnDebugMode)
    
    afGetUriageRenkeiInformation = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[売上区分CD] "
    xSql = xSql & "      ,[POS種別] "
    xSql = xSql & "      ,[外部システム売上コード] "
    xSql = xSql & "  FROM [WM_売上区分連携] WITH(NOLOCK) "
    xSql = xSql & "  WHERE "
    xSql = xSql & "      [SessionID] = ? "
    xSql = xSql & "  AND [作成日時]  = ? "
    xSql = xSql & "  AND [サーバー名]  = ? "
    xSql = xSql & "  AND [企業CD]    = ? "
    xSql = xSql & "  AND [店舗CD]    = ? "
    xSql = xSql & "  ORDER BY [売上区分CD] "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call csOutputLogDebug("afGetUriageRenkeiInformation(tourokuLoad_meisai.asp)", "xSql = " & xSql, agblnDebugMode)
    
    Set apWorkUriageRenkei = cfSelectArrayData(xSql, xParameterList, "afGetUriageRenkeiInformation(tourokuLoad_meisai.asp)")

    Select Case apWorkUriageRenkei.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apWorkUriageRenkei.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    Call csOutputLogDebug("afGetUriageRenkeiInformation(tourokuLoad_meisai.asp)", "afGetUriageRenkeiInformation End code = " & aplngResultCode, agblnDebugMode)
    afGetUriageRenkeiInformation = True


End Function

Function afGetNebikiKubunInformation()
'************************************************************************
'*  関数名      : afGetNebikiKubunInformation()
'*  機能概要    : 値引区分の情報を取得する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    Call csOutputLogDebug("afGetNebikiKubunInformation(tourokuLoad_meisai.asp)", "afGetNebikiKubunInformation Start", agblnDebugMode)
    
    afGetNebikiKubunInformation = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT * FROM ( "
    xSql = xSql & "SELECT [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[値引区分CD] "
    xSql = xSql & "      ,[値引区分] "
    xSql = xSql & "      ,[項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & "  FROM [WM_値引区分] WITH(NOLOCK) "
    xSql = xSql & "  WHERE "
    xSql = xSql & "      [SessionID] = ? "
    xSql = xSql & "  AND [作成日時]  = ? "
    xSql = xSql & "  AND [サーバー名]  = ? "
    xSql = xSql & "  AND [企業CD]    = ? "
    xSql = xSql & "  AND [店舗CD]    = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "UNION ALL "
    xSql = xSql & "SELECT [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[値引区分CD] "
    xSql = xSql & "      ,[値引区分] "
    xSql = xSql & "      ,[項目名] "
    xSql = xSql & "      ,[POS区分] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[優先順位] "
    xSql = xSql & "  FROM [WM_値引区分2] WITH(NOLOCK) "
    xSql = xSql & "  WHERE "
    xSql = xSql & "      [SessionID] = ? "
    xSql = xSql & "  AND [作成日時]  = ? "
    xSql = xSql & "  AND [サーバー名]  = ? "
    xSql = xSql & "  AND [企業CD]    = ? "
    xSql = xSql & "  AND [店舗CD]    = ? "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    xSql = xSql & "  ) TBL_UNION "
    xSql = xSql & "  ORDER BY [値引区分CD] "
    Call csOutputLogDebug("afGetNebikiKubunInformation(tourokuLoad_meisai.asp)", "xSql = " & xSql, agblnDebugMode)
    
    Set apWorkNebikiKubun = cfSelectArrayData(xSql, xParameterList, "afGetNebikiKubunInformation(tourokuLoad_meisai.asp)")

    Select Case apWorkNebikiKubun.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apWorkNebikiKubun.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    Call csOutputLogDebug("afGetNebikiKubunInformation(tourokuLoad_meisai.asp)", "afGetNebikiKubunInformation End code = " & aplngResultCode, agblnDebugMode)
    afGetNebikiKubunInformation = True


End Function

Function afGetNebikiRenkeiInformation()
'************************************************************************
'*  関数名      : afGetNebikiRenkeiInformation()
'*  機能概要    : 値引区分の情報を取得する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    Call csOutputLogDebug("afGetNebikiRenkeiInformation(tourokuLoad_meisai.asp)", "afGetNebikiRenkeiInformation Start", agblnDebugMode)
    
    afGetNebikiRenkeiInformation = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT [SessionID] "
    xSql = xSql & "      ,[作成日時] "
    xSql = xSql & "      ,[サーバー名] "
    xSql = xSql & "      ,[企業CD] "
    xSql = xSql & "      ,[店舗CD] "
    xSql = xSql & "      ,[値引区分CD] "
    xSql = xSql & "      ,[外部システム値引コード] "
    xSql = xSql & "  FROM [WM_値引区分連携] "
    xSql = xSql & "  WHERE "
    xSql = xSql & "      [SessionID] = ? "
    xSql = xSql & "  AND [作成日時]  = ? "
    xSql = xSql & "  AND [サーバー名]  = ? "
    xSql = xSql & "  AND [企業CD]    = ? "
    xSql = xSql & "  AND [店舗CD]    = ? "
    xSql = xSql & "  ORDER BY [値引区分CD] "
    Call xParameterList.AddVarchar(apstrSessionId, 20)      'SESSIONID, varchar(20)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddVarchar(apstrServerName, 20)     'サーバ名, varchar(20)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call csOutputLogDebug("afGetNebikiRenkeiInformation(tourokuLoad_meisai.asp)", "xSql = " & xSql, agblnDebugMode)
    
    Set apWorkNebikiRenkei = cfSelectArrayData(xSql, xParameterList, "afGetNebikiRenkeiInformation(tourokuLoad_meisai.asp)")
    Select Case apWorkNebikiRenkei.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apWorkNebikiRenkei.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    Call csOutputLogDebug("afGetNebikiRenkeiInformation(tourokuLoad_meisai.asp)", "afGetNebikiRenkeiInformation End code = " & aplngResultCode, agblnDebugMode)
    afGetNebikiRenkeiInformation = True

End Function


Function afGetTicketInformation()
'************************************************************************
'*  関数名      : afGetTicketInformation()
'*  機能概要    : チケットの情報を取得する
'*  引数        : 無し
'*  備考        : vUriageNebiki…0：売上、1：値引
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx

    Call csOutputLogDebug("afGetTicketInformation(tourokuLoad_meisai.asp)", "afGetTicketInformation Start", agblnDebugMode)
    
    afGetTicketInformation = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & "SELECT [企業CD] "
    xSql = xSql & "      ,[ﾁｹｯﾄCD] "
    xSql = xSql & "      ,[ﾁｹｯﾄ区分] "
    xSql = xSql & "      ,[名称] "
    xSql = xSql & "  FROM [M_売上ﾁｹｯﾄ] WITH(NOLOCK) "
    xSql = xSql & "  WHERE "
    xSql = xSql & "      [企業CD]        = ? "
    xSql = xSql & "  ORDER BY [ﾁｹｯﾄCD] "
    Call xParameterList.AddNumeric(aplngKigyoCd , 8, 0)      '企業CD,    numeric(8, 0)
    
    Set apUsableTicket = cfSelectArrayData(xSql, xParameterList, "afGetTicketInformation(tourokuLoad_meisai.asp)")
    Select Case apUsableTicket.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
    Case Else
        'SQL_NG
        If apUsableTicket.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    Call csOutputLogDebug("afGetTicketInformation(tourokuLoad_meisai.asp)", "afGetTicketInformation End code = " & aplngResultCode, agblnDebugMode)
    afGetTicketInformation = True


End Function

Function afGetTaxTypeInformation()
'************************************************************************
'*  関数名      : afGetTaxTypeInformation()
'*  機能概要    : 税種類の情報を取得する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xSql
    Dim xParameterList
    Dim xDBResult
    Dim xIdx
    Dim xMaxCount
    Dim xWorkTaxTypeDefault()

    Call csOutputLogDebug("afGetTaxTypeInformation(tourokuLoad_meisai.asp)", "afGetTaxTypeInformation Start", agblnDebugMode)
    
    afGetTaxTypeInformation = False
    
    Set xParameterList = New ParameterList

    'SQL文(表示用リスト取得)
    xSql = ""
    xSql = xSql & " SELECT" 
    xSql = xSql & "   税種類CD" 
    xSql = xSql & "   , 税種類名称" 
    xSql = xSql & "   , 消費税区分"
    xSql = xSql & "   , 消費税率区分" 
    xSql = xSql & "   , 新消費税区分"
    xSql = xSql & "   , 新消費税率区分" 
    xSql = xSql & "   , 税種類設定ﾌﾗｸﾞ"
    xSql = xSql & "   , CASE WHEN 新税種類開始日 = '9999/99/99' THEN '' ELSE 新税種類開始日 END AS 新税種類開始日"
    xSql = xSql & " FROM WM_売上ﾃﾞｰﾀ取込_税種類設定 WITH(NOLOCK)" 
    xSql = xSql & "   LEFT JOIN WM_売上ﾃﾞｰﾀ取込管理_付加情報 WITH(NOLOCK)"
    xSql = xSql & "     ON WM_売上ﾃﾞｰﾀ取込管理_付加情報.作成日時 = WM_売上ﾃﾞｰﾀ取込_税種類設定.作成日時" 
    xSql = xSql & "     AND WM_売上ﾃﾞｰﾀ取込管理_付加情報.SESSIONID = WM_売上ﾃﾞｰﾀ取込_税種類設定.SESSIONID" 
    xSql = xSql & "     AND WM_売上ﾃﾞｰﾀ取込管理_付加情報.サーバー名 = WM_売上ﾃﾞｰﾀ取込_税種類設定.サーバー名"
	xSql = xSql & "     AND WM_売上ﾃﾞｰﾀ取込管理_付加情報.企業CD = WM_売上ﾃﾞｰﾀ取込_税種類設定.企業CD"
	xSql = xSql & "     AND WM_売上ﾃﾞｰﾀ取込管理_付加情報.店舗CD = WM_売上ﾃﾞｰﾀ取込_税種類設定.店舗CD"
	xSql = xSql & "     AND WM_売上ﾃﾞｰﾀ取込管理_付加情報.POS種別 = WM_売上ﾃﾞｰﾀ取込_税種類設定.POS種別"
    xSql = xSql & " WHERE"
    xSql = xSql & "   WM_売上ﾃﾞｰﾀ取込_税種類設定.AspitID = ?"
    xSql = xSql & "   AND WM_売上ﾃﾞｰﾀ取込_税種類設定.作成日時 = ?"
    xSql = xSql & "   AND WM_売上ﾃﾞｰﾀ取込_税種類設定.企業CD = ?"
    xSql = xSql & "   AND WM_売上ﾃﾞｰﾀ取込_税種類設定.店舗CD = ?"
    xSql = xSql & "   AND WM_売上ﾃﾞｰﾀ取込_税種類設定.POS種別 = ?"
    Call xParameterList.AddVarchar(apstrAspitID, 60)        'AspitID, varchar(60)
    Call xParameterList.AddVarchar(apstrWorkCreateDate, 19) '作成日時, varchar(19)
    Call xParameterList.AddNumeric(aplngKigyoCd, 8, 0)      '企業CD, numeric(8, 0)
    Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)      '店舗CD, numeric(4, 0)
    Call xParameterList.AddNumeric(aplngPosType, 2, 0)      'POS種別, numeric(2, 0)
    xSql = xSql & " ORDER BY 税種類CD"
    Call csOutputLogDebug("afGetTaxTypeInformation(tourokuLoad_meisai.asp)", "xSql = " & xSql, agblnDebugMode)
    
    Set apWorkTaxType = cfSelectArrayData(xSql, xParameterList, "afGetTaxTypeInformation(tourokuLoad_meisai.asp)")

    Select Case apWorkTaxType.Code
    Case SQL_SUCCESS
    Case SQL_DATA_NONE
        'デフォルト値をセット
        Select Case aplngPosType
        Case P_CON_POSTYPE_TEC, P_CON_POSTYPE_JSP
            xMaxCount = P_CON_TAX_TYPE_MAX_TEC
            ReDim xWorkTaxTypeDefault(7, xMaxCount - 1)
            '税種類名称
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_TYPE_NAME, 0) = "課税１"
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_TYPE_NAME, 1) = "課税２"
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_TYPE_NAME, 2) = "課税３"
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_TYPE_NAME, 3) = "課税４"
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_TYPE_NAME, 4) = "課税５"
            '消費税区分
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN, 0) = P_CON_TAX_KUBUN_SOTOZEI
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN, 1) = P_CON_TAX_KUBUN_UCHIZEI
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN, 2) = P_CON_TAX_KUBUN_SOTOZEI
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN, 3) = P_CON_TAX_KUBUN_UCHIZEI
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN, 4) = P_CON_TAX_KUBUN_HIKAZEI
            '消費税率区分
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN, 0) = P_CON_TAX_RATE_KUBUN_REDUCED
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN, 1) = P_CON_TAX_RATE_KUBUN_REDUCED
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN, 2) = P_CON_TAX_RATE_KUBUN_STANDARD
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN, 3) = P_CON_TAX_RATE_KUBUN_STANDARD
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN, 4) = P_CON_TAX_RATE_KUBUN_STANDARD
            '新消費税区分
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN_NEW, 0) = P_CON_TAX_KUBUN_SOTOZEI
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN_NEW, 1) = P_CON_TAX_KUBUN_UCHIZEI
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN_NEW, 2) = P_CON_TAX_KUBUN_SOTOZEI
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN_NEW, 3) = P_CON_TAX_KUBUN_UCHIZEI
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN_NEW, 4) = P_CON_TAX_KUBUN_HIKAZEI
            '新消費税率区分
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN_NEW, 0) = P_CON_TAX_RATE_KUBUN_REDUCED
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN_NEW, 1) = P_CON_TAX_RATE_KUBUN_REDUCED
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN_NEW, 2) = P_CON_TAX_RATE_KUBUN_STANDARD
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN_NEW, 3) = P_CON_TAX_RATE_KUBUN_STANDARD
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN_NEW, 4) = P_CON_TAX_RATE_KUBUN_STANDARD
        Case P_CON_POSTYPE_CXD, P_CON_POSTYPE_BT4000
            xMaxCount = P_CON_TAX_TYPE_MAX_CXD
            ReDim xWorkTaxTypeDefault(7, xMaxCount - 1)
            '税種類名称
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_TYPE_NAME, 0) = "税テーブル１"
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_TYPE_NAME, 1) = "税テーブル２"
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_TYPE_NAME, 2) = "税テーブル３"
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_TYPE_NAME, 3) = "税テーブル４"
            '消費税区分
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN, 0) = P_CON_TAX_KUBUN_UCHIZEI
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN, 1) = P_CON_TAX_KUBUN_SOTOZEI
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN, 2) = P_CON_TAX_KUBUN_UCHIZEI
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN, 3) = P_CON_TAX_KUBUN_SOTOZEI
            '消費税率区分
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN, 0) = P_CON_TAX_RATE_KUBUN_STANDARD
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN, 1) = P_CON_TAX_RATE_KUBUN_STANDARD
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN, 2) = P_CON_TAX_RATE_KUBUN_REDUCED
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN, 3) = P_CON_TAX_RATE_KUBUN_REDUCED
            '新消費税区分
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN_NEW, 0) = P_CON_TAX_KUBUN_UCHIZEI
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN_NEW, 1) = P_CON_TAX_KUBUN_SOTOZEI
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN_NEW, 2) = P_CON_TAX_KUBUN_UCHIZEI
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN_NEW, 3) = P_CON_TAX_KUBUN_SOTOZEI
            '新消費税率区分
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN_NEW, 0) = P_CON_TAX_RATE_KUBUN_STANDARD
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN_NEW, 1) = P_CON_TAX_RATE_KUBUN_STANDARD
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN_NEW, 2) = P_CON_TAX_RATE_KUBUN_REDUCED
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN_NEW, 3) = P_CON_TAX_RATE_KUBUN_REDUCED     
        End Select
        For xIdx = 0 To xMaxCount - 1
            '税種類CD
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_TAX_TYPE_CD, xIdx) = xIdx + 1
            '税種類設定ﾌﾗｸﾞ
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_SET_FLAG, xIdx) = 0
            '新税種類開始日
            xWorkTaxTypeDefault(P_CON_IDX_WK_TAX_TYPE_NEW_TAX_TYPE_START_DATE, xIdx) = ""
        Next
        Set apWorkTaxType = cfCreateDBResult(SQL_SUCCESS, UBound(xWorkTaxTypeDefault, 2) + 1, xWorkTaxTypeDefault, 0)
    Case Else
        'SQL_NG
        If apWorkTaxType.IsSystemRetryPossible() Then
            aplngResultCode = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            aplngResultCode = G_CON_RESULT_CODE_NG
        End If
        Set xParameterList = Nothing
        Exit Function
    End Select
    Set xParameterList = Nothing
    
    Call csOutputLogDebug("afGetTaxTypeInformation(tourokuLoad_meisai.asp)", "afGetTaxTypeInformation End code = " & aplngResultCode, agblnDebugMode)
    afGetTaxTypeInformation = True

End Function

Sub asCreateHtml_TourokuCommon()
'************************************************************************
'*  関数名      : asCreateHtml_TourokuCommon()
'*  機能概要    : 検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************

    Dim xKigyoName   
    Dim xTenpoName   
    Dim xMakerName   
    Dim xFormatName  
    Dim xPosName     
    Dim xKeiroName   
    Dim xSotsuStatus 

    If aplngDataCount > 0 Then
        xKigyoName   = apMeisaiDBResult.RecordTbl(P_CON_IDX_KIGYONAME, 0)
        If xKigyoName <> "" Then
            xKigyoName = "(" & apMeisaiDBResult.RecordTbl(P_CON_IDX_KIGYOCD, 0) & ")" & xKigyoName
        End If
        xTenpoName   = apMeisaiDBResult.RecordTbl(P_CON_IDX_TENPONAME, 0)
        If xTenpoName <> "" Then
            xTenpoName = "(" & apMeisaiDBResult.RecordTbl(P_CON_IDX_TENPOCD, 0) & ")" & xTenpoName
        End If
        xMakerName   = apMeisaiDBResult.RecordTbl(P_CON_IDX_MAKERNAME, 0)
        xFormatName  = apMeisaiDBResult.RecordTbl(P_CON_IDX_FORMATNAME, 0)
        xPosName     = apMeisaiDBResult.RecordTbl(P_CON_IDX_POSNAME, 0)
        xKeiroName   = apMeisaiDBResult.RecordTbl(P_CON_IDX_KEIRONAME, 0)
        xSotsuStatus = ""
    Else
        xKigyoName   = ""
        xTenpoName   = ""
        xMakerName   = ""
        xFormatName  = ""
        xPosName     = ""
        xKeiroName   = ""
        xSotsuStatus = ""
    End If
%>

    <% 
    If aplngNextGamenNo <> P_CON_GAMEN_NO_1 Then
    %>
    <div id="idDivProgressBar">
        <table id="idTblProgressBar">
            <tr>
            <%
                Dim xIdx
                For xIdx = 2 to P_CON_GAMEN_NO_MAX
                    If aplngProgressBar(xIdx) = 0 Then      '0：OFF（使うけど今じゃない）
                    %>
                        <td>
                            <img src="<% cwStr(apstrProgressBarImagePath_Off(xIdx)) %>" >
                        </td>
                    <%
                    ElseIf aplngProgressBar(xIdx) = 1 Then  '1：ON （使用中画面）
                    %>
                        <td>
                            <img src="<% cwStr(apstrProgressBarImagePath_On(xIdx)) %>" >
                        </td>
                    <%
                    End If
                Next
            %>
            </tr>
        </table>
    </div>
    <br />
    <% 
    End If
    %>

    <div class="clearfix divKensakuJyoken " style="width:920px;margin : 5px;" >
        <table>
        <tr>
            <td width="150px">企業名</td>
            <td>：</td>
            <td width="300px"><% cwStr(xKigyoName) %></td>
            <td width="150px">店舗名</td>
            <td>：</td>
            <td width="300px"><% cwStr(xTenpoName) %></td>
        </tr>
        <tr>
            <td>売上連携メーカー</td>
            <td>：</td>
            <td><% cwStr(xMakerName) %></td>
            <td>フォーマット</td>
            <td>：</td>
            <td><% cwStr(xFormatName) %></td>
        </tr>
        <tr>
            <td>機種名</td>
            <td>：</td>
            <td colspan = "4"><% cwStr(xPosName) %></td>
        </tr>
        <tr>
            <td>経路</td>
            <td>：</td>
            <td><% cwStr(xKeiroName) %></td>
            <td>疎通状態</td>
            <td>：</td>
            <%
                Dim xColor
                Dim xBold
                If aplngSotsuResultCd = P_CON_SOTSU_RESULTCD_ERROR Then
                    xColor = "red"
                    xBold  = "bold"
                Else
                    xColor = "black"
                    xBold  = "normal"
                End If

            %>
            <td><label style="font-weight:<% cwStr(xBold) %>;color:<% cwStr(xColor) %>"><% cwStr(apstrSotsuResultName) %></label>
            </td>
        </tr>
        </table>
    </div>
    
        <table width="950px" style="margin-top:10px;">
            <tr>
                <td align="left" >
                    <% If aplngDisplayPrevButton = P_CON_BUTTON_DISPLAY_YES Then '事前に判定しておいた「ボタン使用可不可」により判定' %>
                        <img src="<% cwStr(G_CON_IMG_BTN_SUB_PREV) %>" name="imgBtnPrev" class="img_button" onclick="">
                    <% End If %>
                </td>
                <td align="right">
                    <% If aplngLastGamenFlg = 0 Then '最終画面じゃないときだけ次へボタンを編集' %>
                        <img src="<% cwStr(G_CON_IMG_BTN_SUB_NEXT) %>" name="imgBtnNext" class="img_button" onclick="">
                    <% End If %>
                </td>
            </tr>
            <% '全店準拠の「次へ」ボタン' %>
            <tr>
                <td align="left" >
                </td>
            
                <td align="right">
                <%
                    Dim xstrHiddenZentenNext
                    xstrHiddenZentenNext = "visibility:hidden"
                    If aplngNextGamenNo = P_CON_GAMEN_NO_1 Then
                        If apZentenInformation.RecordCnt <> 0 And aplngTenpoCd <> 0 Then
                            xstrHiddenZentenNext = "visibility:visible"
                            aplngZentenCommitButton = 1
                            If cLng(apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_GAMEN7, 0)) = 1 Or _
                               cLng(apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_GAMEN8, 0)) = 1 Then
                                aplngZentenNextButton = 1
                            End If
                        End If
                    End If 
                %>
                    <img src="<% cwStr(P_CON_IMG_BTN_NEXT_ZENTEN) %>" name="imgBtnZentenNext" id="idBtnZentenNext" class="img_button" onclick="" style=" <% cwStr(xstrHiddenZentenNext) %> " >
                </td>
            </tr>
        </table>
<%

End Sub


Sub asCreateHtml_TourokuUnique()
'************************************************************************
'*  関数名      : asCreateHtml_TourokuUnique()
'*  機能概要    : 登録画面ごとの固有のHTML部分を出力
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    %>
    <%
    Call csOutputLogDebug("asCreateHtml_TourokuUnique(tourokuLoad_meisai.asp)", "aplngNextGamenNo = " & aplngNextGamenNo, agblnDebugMode)
    '次に描画すべき画面番号により、描画内容変更
    Select Case aplngNextGamenNo
        Case P_CON_GAMEN_NO_1      '次画面１：新規
            Call asCreateHtml_New()
        Case P_CON_GAMEN_NO_2      '次画面２：コピー元選択
            Call asCreateHtml_CopyWith()
        Case P_CON_GAMEN_NO_3      '次画面３：経路
            Call asCreateHtml_Route()
        Case P_CON_GAMEN_NO_4      '次画面４：売上実績
            Call asCreateHtml_UriageJisseki()
        Case P_CON_GAMEN_NO_5      '次画面５：マスタ
            Call asCreateHtml_Master()
        Case P_CON_GAMEN_NO_6      '次画面６：詳細
            Call asCreateHtml_Detail()
        Case P_CON_GAMEN_NO_7      '次画面７：売上区分
            Call asCreateHtml_UriageKubun()
        Case P_CON_GAMEN_NO_8      '次画面８：値引区分
            Call asCreateHtml_NebikiKubun()
        Case P_CON_GAMEN_NO_9      '次画面９：税種類
            Call asCreateHtml_TaxType()
    End Select

End Sub


Sub asCreateHtml_New()
'************************************************************************
'*  関数名      : asCreateHtml_New()
'*  機能概要    : 新規作成画面出力（画面番号１）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdx
    Call csOutputLogDebug("asCreateHtml_New(tourokuLoad_meisai.asp)", "新規画面作成開始（画面１）", agblnDebugMode)

    Dim xstrPosNameDisabled
    xstrPosNameDisabled = "disabled"
    If aplngTenpoCd <> 0 Then
        If apUsablePosName.RecordCnt > 0 Then
            xstrPosNameDisabled = ""
        End If
    End If
%>
    <div style="width:800px; position:relative; top:0px; left:0px;">
        <table class="tbl_radius tbl_border" style="width:75%">
            <tr>
                <% 
                If aplngKigyoCd <> 0 Then
                    Call csOutputLogDebug("asCreateHtml_New(tourokuLoad_meisai.asp)", "企業はラベル", agblnDebugMode)
                %>
                    <td class="cell_header" style="width:150px">
                        企業名
                    </td>
                    <td class="cell_field" >
                        <label>
                        <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KIGYONAME, 0)) %>
                        </label>
                        <input type="hidden" value="<% cwStr(aplngKigyoCd) %>" id="idUsableKigyoNew"/>
                    </td>
                    <%
                    Call csOutputLogDebug("asCreateHtml_New(tourokuLoad_meisai.asp)", "企業はラベル→OK", agblnDebugMode)
                Else
                    %>
                    <td class="cell_header_search KigyoSearchAreaOpener" style="width:150px" id="idTdUsableKigyo">
                        企業名
                        <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" width="40px" height="20px" style="vertical-align: middle;">
			            <input type="hidden" aspitignore="true" class="Id_SelectBox" value="idUsableKigyoNew" />
			            <input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			            <input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
                    </td>
                    <td class="cell_field" >
			            <select id="idUsableKigyoNew" class="sel_100per" size="1">
			            </select>
			            <input type="hidden" aspitignore="true" id="idUsableKigyoNew_FlagNoSelect"  value="1">
			            <input type="hidden" aspitignore="true" id="idUsableKigyoNew_NoSelectLabelType"  value="<% cwStr(G_CON_NOSELECT_LABEL_TYPE_BLANK) %>">
			            <input type="hidden" aspitignore="true" id="idUsableKigyoNew_InitValue"  value="0">
                        <input type="hidden" aspitignore="true" id="idUsableKigyoNew_ValueType"     value="<% cwStr(G_CON_KIGYO_SELECT_VALUE_TYPE_CODE) %>">
                        <input type="hidden" aspitignore="true" id="idUsableKigyoNew_DataFilterKubun"  value="<% cwStr(G_CON_KIGYO_DATA_FILTER_NONE) %>">

                        <% Call csIncludeKigyoSelectHeader_Param("idUsableKigyoNew", agblnDebugMode)  %>
                        <% Call csIncludeKigyoSearchHeader_Param(False, agblnDebugMode) %>
                    </td>
                <%
                End If
                %>
            </tr>
            <tr>
                <%
                If aplngKigyoCd <> 0 Then
                    Call csOutputLogDebug("asCreateHtml_New(tourokuLoad_meisai.asp)", "店舗はラベル", agblnDebugMode)
                    %>
                    <td class="cell_header">
                        店舗名
                    </td>
                    <td class="cell_field" >
                        <label>
                        <% 
                        cwStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_TENPONAME, 0)) 
                        %>
                        </label>
                        <input type="hidden" value="1" id="idUsableTenpo_SelectOrLabel" />
                        <input type="hidden" value="<% cwStr(aplngTenpoCd) %>" id="idUsableTenpoNew"/>
                    </td>
                    <%
                    Call csOutputLogDebug("asCreateHtml_New(tourokuLoad_meisai.asp)", "店舗はラベル→OK", agblnDebugMode)
                Else
                    %>
		            <td id="idTdUsableTenpo" class="cell_header_search Tenpo_tmfk10_SearchAreaOpener" >
		                店舗名
			            <img src="<% cwStr(G_CON_IMG_ICON_SEARCH_ICON_TM) %>" width="40px" height="20px" style="vertical-align: middle;">
			            <input type="hidden" aspitignore="true" class="Id_SelectBox" value="idUsableTenpoNew" />
			            <input type="hidden" aspitignore="true" class="LayerTop"  value="" />
			            <input type="hidden" aspitignore="true" class="LayerLeft" value="350px" />
    		            <input type="hidden" aspitignore="true" class="Id_KigyoSelect" value="idUsableKigyoNew" />
    		            <input type="hidden" aspitignore="true" class="Id_SearchType" value="1" />
		            </td>
		            <td class="cell_field" style="padding: 5px;" colspan="3">
			            <select id="idUsableTenpoNew" class="sel_100per"  >
			            </select>
			            <input type="hidden" aspitignore="true" id="idUsableTenpoNew_FlagNoSelect"  value="0">
			            <input type="hidden" aspitignore="true" id="idUsableTenpoNew_InitValue"  value="-1">
    		            <input type="hidden" aspitignore="true" id="idUsableTenpoNew_IdKigyoSelect" value="idUsableKigyoNew" />
    		            <input type="hidden" aspitignore="true" id="idUsableTenpoNew_SearchType" value="1" />
                        <input type="hidden" value="0" id="idUsableTenpo_SelectOrLabel" />
		            </td>
                    <%
                End If
            %>
            </tr>
            <tr>
                <td class="cell_header">ＰＯＳメーカー</td>
                <td class="cell_field" >
                <% If aplngKigyoCd <> 0 Then %>
                    <label>
                        <% cwStr(apstrMakerName) %>
                    </label>
                    <input type="hidden" id="idUsableMaker" value="<% cwStr(aplngMakerCd) %>" />
                <% Else %>
                    <% 'メーカーのSELECTBOX作成（POS端末登録と同じため、共通化）
                    Call asCreateHtml_UsableMaker("")
                    %>
                <% End If %>
                </td>
            </tr>
            <tr>
                <td class="cell_header">フォーマット</td>
                <td class="cell_field" >
                    <div id="divUsableFormat">
                    <% If aplngKigyoCd <> 0 Then %>
                        <label>
                            <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_FORMATNAME, 0)) %>
                        </label>
                        <input type="hidden" id="idUsableFormat" value="<% cwStr(aplngPosType) %>" />
                    <% Else %>
                        <select id="idUsableFormat" class="sel_100per">
                            <option value="-1"></option>
                        <%
                        For xIdx = 0 To apUsableFormat.RecordCnt - 1
                        %>
                            <option value="<% cwStr(apUsableFormat.RecordTbl(P_CON_IDX_FORMAT_POSTYPE, xIdx)) %>" <% cwStr(cfCompareToSelected(aplngPosType, apUsableFormat.RecordTbl(P_CON_IDX_FORMAT_POSTYPE, xIdx))) %>>
                                <% cwStr(apUsableFormat.RecordTbl(P_CON_IDX_FORMAT_FORMATNAME, xIdx)) %>
                            </option>
                        <%
                        Next
                        %>
                        </select>
                    <% End If %>
                    </div>
                </td>
            </tr>
            <tr>
                <td class="cell_header">機種名</td>
                <td class="cell_field" >
                    <div id="divUsablePosName">
                    <% Call asCreateHtml_UsablePosName(xstrPosNameDisabled, apMeisaiDBResult.RecordTbl(P_CON_IDX_POSNAME, 0)) %>
                    </div>
                </td>
            </tr>

            <% If aplngKigyoCd <> 0 Then %>
                <div style="visibility:hidden">
                    <input type="radio" name="nameCopyWithYesNo" id="idCopyWithYesNo_0" value="0" checked />
                </div>
            <% Else %>
            <tr>
                <td class="cell_header">参照元データ有無</td>
                <td class="cell_field" >
                    <label for="idCopyWithYesNo_0">
                        <input type="radio" name="nameCopyWithYesNo" id="idCopyWithYesNo_0" value="0" checked />
                        参照元無し（完全新規）
                    </label>
                    <label for="idCopyWithYesNo_1">
                        <input type="radio" name="nameCopyWithYesNo" id="idCopyWithYesNo_1" value="1" />
                        参照元有り（コピー新規）
                    </label>
                </td>
            </tr>
            <% End If %>
        </table>
    </div>
    <br />
    <div style="width:800px; position:relative; top:0px; left:0px;">
        <%
            '集信終了日に関する判定情報を取得
            Dim xstrDisabledRadio
            Dim xstrDisabledSelect
            Dim xstrCheckedRadio0
            Dim xstrCheckedRadio1
            Dim xstrCheckedCheckBox
            '日付未設定時は、disabled
            If aplngDataCount = 0 Then
                xstrDisabledRadio  = "disabled"
                xstrDisabledSelect = "disabled"
                xstrCheckedCheckBox = ""
            Else
                If apMeisaiDBResult.RecordTbl(P_CON_IDX_FUKA_SHUSHINENDDAY, 0) = "" Then
                    xstrDisabledRadio  = "disabled"
                    xstrDisabledSelect = "disabled"
                    xstrCheckedRadio0 = ""
                    xstrCheckedRadio1 = ""
                    xstrCheckedCheckBox = ""
                    apdateShushinEndDay = DateAdd("d", 1, cdate(left(apstrWorkCreateDate, 10)))
                Else
                    xstrDisabledRadio  = ""
                    xstrDisabledSelect = ""
                    xstrCheckedRadio0 = ""
                    xstrCheckedRadio1 = "checked"
                    xstrCheckedCheckBox = "checked"
                    apdateShushinEndDay = apMeisaiDBResult.RecordTbl(P_CON_IDX_FUKA_SHUSHINENDDAY, 0)
                End If
            End If
        %>
        <table class="tbl_radius tbl_border" style="width:75%;">
            <tr>
                <td class="cell_header" style="width:150px">集信終了日</td>
                <td class="cell_field" >
                    <label for="idCheckShushinEndDay">
                        <input type="checkbox" id="idCheckShushinEndDay" value="1" <% cwStr(xstrCheckedCheckBox) %>/>
                        集信終了に設定
                    </label>
                    <br />
                    <label for="idRadioShushinEndDay_0">
                        <input type="radio" name="nameRadioShushinEndDay" id="idRadioShushinEndDay_0" value="0" <% cwStr(xstrCheckedRadio0) %> <% cwStr(xstrDisabledRadio) %>/>
                        当日を設定
                    </label>
                    <br />
                    <label for="idRadioShushinEndDay_1">
                        <input type="radio" name="nameRadioShushinEndDay" id="idRadioShushinEndDay_1" value="1" <% cwStr(xstrCheckedRadio1) %> <% cwStr(xstrDisabledRadio) %>/>
                        日付を指定
                    </label>
                    <br />
                    <select id="dateShushinEndDay_Y" aspitdate="true" <% cwStr(xstrDisabledSelect) %> >
                        <% Call csMakeNumberList(P_CON_MIN_YEAR, P_CON_MAX_YEAR, 4, cfYear(apdateShushinEndDay), "") %>
                    </select>年
                    <select id="dateShushinEndDay_M" aspitdate="true" <% cwStr(xstrDisabledSelect) %> >
                        <% Call csMakeNumberList(1, 12, 2, cfMonth(apdateShushinEndDay), "") %>
                    </select>月
                    <select id="dateShushinEndDay_D" aspitdate="true" <% cwStr(xstrDisabledSelect) %> >
                        <% Call csMakeNumberList(1, 31, 2, cfDay(apdateShushinEndDay), "") %>
                    </select>日
                    <span id="dateShushinEndDay_W"><% cwStr("(" & WeekdayName(Weekday(apdateShushinEndDay), True) & ")") %></span>
                    <img name="imgShusinEndDay_Calender" id="dateShushinEndDay_Cal" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します" <% cwStr(xstrDisabledSelect) %> />
                    <input type="hidden" id="idShushinEndDay" value="<% cwStr(apdateShushinEndDay) %>" />
                </td>

            </tr>

        </table>
    </div>
    <br />
    <div style="width:800px; position:relative; top:0px; left:0px;">
        <table class="tbl_radius tbl_border" style="width:75%;">
            <tr>
                <td class="cell_header" style="width:150px">店舗コメント</td>
                <td class="cell_field" >
                    <input type="text" class="txt_100per" id="idTenpoComment" maxlength="200" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_FUKA_EXPLANATION, 0)) %>" />
                </td>
            </tr>

        </table>
    </div>
    <%
    'POS種別が「全店設定使用できるか？」と、その企業POS種別で「全店設定がすでにあるか？」をチェック
    Dim xlngUsableZenten
    Dim xlngExistsZentenWithPosType

    If apPosTypeInformation.RecordCnt <> 0 Then
        xlngUsableZenten = apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_ZENTENUSE, 0)
    Else
        xlngUsableZenten = 0
    End If

    If apZentenInformation.RecordCnt <> 0 Then
        xlngExistsZentenWithPosType = apZentenInformation.RecordCnt
    Else
        xlngExistsZentenWithPosType = 0
    End If
    %>
    <input type="hidden" id="idUsableZenten" value="<% cwStr(xlngUsableZenten) %>" />
    <input type="hidden" id="idExistsZentenWithPosType" value="<% cwStr(xlngExistsZentenWithPosType) %>" />
<%
End Sub

Sub asCreateHtml_CopyWith()
'************************************************************************
'*  関数名      : asCreateHtml_CopyWith()
'*  機能概要    : コピー元データ選択画面出力（画面番号２）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdx 
    %>
    <div style="width:800px; position:relative; top:0px; left:0px;">
        <table class="tbl_radius tbl_border" style="width:75%">

            <tr>
                <td class="cell_header">ＰＯＳメーカー</td>
                <td class="cell_field" >
                    <label>
                        <% cwStr(apstrMakerName) %>
                    </label>
                </td>
            </tr>
            <tr>
                <td class="cell_header">フォーマット</td>
                <td class="cell_field" >
                    <label>
                        <% cwStr(apstrFormatName) %>
                    </label>
                </td>
            </tr>

            <tr>
                <td class="cell_header" style="width:150px">企業名</td>
                <td class="cell_field" >
                <% 
                    If aplngKigyoCd = 0 Then
                        %>
                        <label for="lblUsableKigyo">
                        <% cwStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KIGYONAME, 0)) %>
                        </label>
                        <input type="hidden" id="idUsableKigyoCopyWith" value="0" />
                        <%
                    Else
                        %>
                        <select id="idUsableKigyoCopyWith" class="sel_100per" >
                            <option value="0"></option>
                        <%
                        For xIdx = 0 To apUsableKigyo.RecordCnt - 1
                        %>
                            <option value="<% cwStr(apUsableKigyo.RecordTbl(P_CON_IDX_KIGYO_KIGYOCD, xIdx)) %>" <% cwStr(cfCompareToSelected(aplngKigyoCd, apUsableKigyo.RecordTbl(P_CON_IDX_KIGYO_KIGYOCD, xIdx))) %>>
                                （<% cwStr(apUsableKigyo.RecordTbl(P_CON_IDX_KIGYO_KIGYOCD, xIdx)) %>）<% cwStr(apUsableKigyo.RecordTbl(P_CON_IDX_KIGYO_KIGYONAME, xIdx)) %>
                            </option>
                        <%
                        Next
                        %>
                        </select>
                        <%
                    End If
                %>
                </td>
            </tr>
            <tr>
                <td class="cell_header">店舗名</td>
                <td class="cell_field" >
                    <div id="divUsableTenpo_CopyWith">
                    <%
                        '再描画と同一処理
                        Call asCreateHtml_UsableTenpo_CopyWith("")
                    %>
                    </div>
                </td>
            </tr>
        </table>
    </div>
    <%
End Sub

Sub asCreateHtml_Route()
'************************************************************************
'*  関数名      : asCreateHtml_Route()
'*  機能概要    : 経路選択画面出力（画面番号３）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************

    Dim aplngKeiroFixed

    '経路が固定（変更不可）か判定
    aplngKeiroFixed = 0
    If aplngNewOrUpdMode = P_CON_DISPLAY_MODE_UPDATE And aplngFollowZentenOrNot > 0 And aplngTenpoCd = 0 Then
        aplngKeiroFixed = 1
    End If

    %>
    <div style="width:800px; position:relative; top:0px; left:0px;">
        <table class="tbl_radius tbl_border" style="width:75%">

            <tr>
                <td class="cell_header" style="text-align:center">経路</td>
            </tr>
            <tr>
                <td class="cell_field">
                <% If aplngKeiroFixed = 0 Then %>
                    <select id="idUsableKeiro" class="sel_100per" >
                        <option value="0"></option>
                        <%
                        Dim xIdx
                        For xIdx = 0 To apUsableKeiro.RecordCnt - 1
                            Call csOutputLogDebug("asCreateHtml_Route(tourokuLoad_meisai.asp)", "経路ループ：IDX = " & xIdx, agblnDebugMode)
                        %>
                            <option value="<% cwStr(apUsableKeiro.RecordTbl(P_CON_IDX_KEIRO_KEIROCD, xIdx)) %>" <% cwStr(cfCompareToSelected(aplngKeiroCd, apUsableKeiro.RecordTbl(P_CON_IDX_KEIRO_KEIROCD, xIdx))) %>>
                                <% cwStr(apUsableKeiro.RecordTbl(P_CON_IDX_KEIRO_KEIRONAME, xIdx)) %>
                            </option>
                        <% 
                        Next 
                        %>
                    </select>
                <% Else %>
                    <span><% cwStr(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_KEIRONAME, 0)) %></span>
                    <input type="hidden" id="idUsableKeiro" value="<% cwStr(aplngKeiroCd) %>"/>
                <% End If %>
                </td>
            </tr>

        </table>
        <br />
        <div id="iddivLoginInformation"  >
            <%
                '経路再描画と同一処理
                Call asCreateHtml_SelectedTenpo()
            %>
        </div>

    </div>

    <%
                            
End Sub


Sub asCreateHtml_UriageJisseki()
'************************************************************************
'*  関数名      : asCreateHtml_UriageJisseki()
'*  機能概要    : 売上実績取込画面出力（画面番号４）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'************************************************************************
    Dim xIdxChohyo
    Dim xIdxJisseki
    Dim xIdxJissekiWrite
    Dim xlngColspan
    xIdxJissekiWrite = 0

    Dim xarrChohyoChkBoxDisabled()
    Dim xlngJissekiFlag
    Dim xlngJissekiSoukanFlag
    '帳票のチェックボックスの使用可不可を判定
    '対応するデータ種別に１つでも「0（無し）、1（あり）」があれば使用可能、「2」は必須なのでダメ
    xlngColspan = apJissekiChohyoSoukan.RecordCnt
    Redim xarrChohyoChkBoxDisabled(apJissekiChohyoSoukan.RecordCnt)
    For xIdxChohyo = 0 to apJissekiChohyoSoukan.RecordCnt - 1
        xarrChohyoChkBoxDisabled(xIdxChohyo) = "disabled='disabled'"
        If (apJissekiChohyoSoukan.RecordTbl(P_CON_IDX_SOUKAN_ID, xIdxChohyo) = "TARC10" Or apJissekiChohyoSoukan.RecordTbl(P_CON_IDX_SOUKAN_ID, xIdxChohyo) = "TAR150") And _
           (aplngPosType = P_CON_POSTYPE_TEC And aplngMakerCd <> P_CON_MAKERCODE_TEC) Then
            '【16_083 TEC固有修正箇所】
            '客層と時間別客層でPOSがTECの場合、メーカーがTECのときのみ「使用可（ﾒｰｶｰが異なれば使用不可）」
        Else
        For xIdxJisseki = 0 To P_CON_IDX_URIAGEJISSEKI_SU - 1
            '帳票に対して、実績が「使用対象」か
            xlngJissekiSoukanFlag = cLng(apJissekiChohyoSoukan.RecordTbl(P_CON_IDX_SOUKAN_JIKANBETSU + xIdxJisseki, xIdxChohyo))
            Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "xIdxChohyo, xIdxJisseki:" & xIdxChohyo & "," & xIdxJisseki, agblnDebugMode)
            Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "xlngJissekiSoukanFlag = " & xlngJissekiSoukanFlag, agblnDebugMode)
            If xlngJissekiSoukanFlag = 1 Then
                '実績がONOFF選択可能か
                xlngJissekiFlag = cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_JIKANBETSU + xIdxJisseki, 0))
                If (xlngJissekiFlag = 1) Then
                    '「帳票に紐づく実績データがある場合」にのみ使用可能
                    xarrChohyoChkBoxDisabled(xIdxChohyo) = ""
                End If
            Else
                '帳票の使用対象外なら、処理続行必要なし（次のデータへ）
            End If
        Next
        End If

    Next

    %>

    <div style="width:auto; position:relative; top:0px; left:0px;">
        <table class="tbl_radius tbl_border" style="width:auto">

            <tr>
                <td class="cell_header" rowspan="3" style="width:150px">取込対象データ種類</td>
                <td class="cell_header" colspan="<% cwStr(xlngColspan) %>" style="text-align:center;">対応帳票</td>
            </tr>
            <tr>
                <%
                For xIdxChohyo = 0 to apJissekiChohyoSoukan.RecordCnt - 1
                %>
                    <% '※帳票表示名称（DBより）に「brタグ」が存在するため、限定的にcwStrではなく「イコール」を使用する' %>
                    <td class="cell_header" style="width:85px; text-align:center;">
                        <label for="idChohyoCheck_<%cwstr(xIdxChohyo)%>">
                        <% =(apJissekiChohyoSoukan.RecordTbl(P_CON_IDX_SOUKAN_CHOHYONAME, xIdxChohyo)) %>
                        </label>
                    </td>
                <%
                Next
                %>
            </tr>
            <tr>
                <%
                For xIdxChohyo = 0 to apJissekiChohyoSoukan.RecordCnt - 1
                    Dim xstrCheckYesNo
                    xstrCheckYesNo = ""
                    If clng(apJissekiChohyoSoukan.RecordTbl(P_CON_IDX_SOUKAN_INITVALUE, xIdxChohyo)) = 2 then
                %>
                        <td class="cell_header" style="text-align:center" >必須
                        <input type="hidden" id="idChohyoCheck_<%cwstr(xIdxChohyo)%>" value="1" />
                        </td>
                <%
                    Else
                        'onchange使用（複数チェックボックス指定）
                        Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "初期値 = " & cfCompareToChecked(1, apJissekiChohyoSoukan.RecordTbl(P_CON_IDX_SOUKAN_INITVALUE, xIdxChohyo)), agblnDebugMode)
                        Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "apJissekiChohyoSoukan.RecordTbl(P_CON_IDX_SOUKAN_INITVALUE, xIdxChohyo) = " & apJissekiChohyoSoukan.RecordTbl(P_CON_IDX_SOUKAN_INITVALUE, xIdxChohyo), agblnDebugMode)
                %>
                        <td class="cell_header" style="text-align:center" >
                        <input type="checkbox" id="idChohyoCheck_<%cwstr(xIdxChohyo)%>" <% cwStr(cfCompareToChecked(1, apJissekiChohyoSoukan.RecordTbl(P_CON_IDX_SOUKAN_INITVALUE, xIdxChohyo))) %> onchange="asChangeChohyoSelection(<% cwStr(xIdxChohyo) %>);" <% cwStr(xarrChohyoChkBoxDisabled(xIdxChohyo)) %> />
                        </td>
                <%
                    End If
                Next
                %>
            </tr>

            <%
            '行自体の表示判定（対象データが対象POS種別で使うかどうか）
            For xIdxJisseki = 0 To P_CON_IDX_URIAGEJISSEKI_SU - 1
                Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "xIdxJisseki = " & xIdxJisseki, agblnDebugMode)
                '時間別が「先頭」なので、そこから「ループ数」分ずらしたフラグの値を取得
                Dim xlngTorikomiFlagValue
                xlngTorikomiFlagValue = cLng(apJisseki.RecordTbl(P_CON_IDX_JISSEKI_JIKANBETSU + xIdxJisseki, 0))

                Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "aplngPosType = " & aplngPosType, agblnDebugMode)
                Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "aplngMakerCd = " & aplngMakerCd, agblnDebugMode)

                '【16_083 TEC固有修正箇所】
                '必須
                '選択可でPOSがTECでない
                '選択可でPOSがTECでﾒｰｶｰがTEC
                '選択可でPOSがTECでﾒｰｶｰがTECでない場合は「客層売上」「時間別客層売上」は除外
                If (xlngTorikomiFlagValue = 2 Or _
                   (xlngTorikomiFlagValue = 1 And aplngPosType <> P_CON_POSTYPE_TEC) Or _ 
                   (xlngTorikomiFlagValue = 1 And aplngPosType =  P_CON_POSTYPE_TEC And aplngMakerCd =  P_CON_MAKERCODE_TEC) Or _
                   (xlngTorikomiFlagValue = 1 And aplngPosType =  P_CON_POSTYPE_TEC And aplngMakerCd <> P_CON_MAKERCODE_TEC And xIdxJisseki <> 3 And xIdxJisseki <> 4)  _
                   ) Then
                    Dim xstrChecked
                    xstrChecked  = ""
                    xstrChecked = afGetJissekiCheck(xIdxJisseki, xlngTorikomiFlagValue) 
                    '表示
                    Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "aparrDataName(xIdxJisseki) = " & aparrDataName(xIdxJisseki), agblnDebugMode)
                    Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "[表示]xlngTorikomiFlagValue = " & xlngTorikomiFlagValue, agblnDebugMode)
                    Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "[フラグ]xstrChecked = " & xstrChecked, agblnDebugMode)
                    %>
                    <tr>
                        <td class="cell_field" >
                            <input type="hidden" id="idJissekiNumber_<% cwStr(xIdxJissekiWrite) %>" value="<% cwStr(xIdxJisseki) %>"/>
                            <%
                            If xlngTorikomiFlagValue = 2 Then
                                'チェックボックス使用不可
                                'onchange使用（複数チェックボックス指定）
                            %>
                                <input type="checkbox" id="idJisseki_<% cwStr(xIdxJissekiWrite) %>" <% cwStr(cfCompareToChecked(xstrChecked, "checked")) %> disabled="disabled" onchange="asChangeJissekiSelection(<% cwStr(xIdxJissekiWrite) %>);" />
                            <%
                            Else
                            %>
                                <input type="checkbox" id="idJisseki_<% cwStr(xIdxJissekiWrite) %>" <% cwStr(cfCompareToChecked(xstrChecked, "checked")) %> onchange="asChangeJissekiSelection(<% cwStr(xIdxJissekiWrite) %>);" />
                            <%
                            End If
                            %>
                            <label for="idJisseki_<% cwStr(xIdxJissekiWrite) %>">
                            <% cwStr(aparrDataName(xIdxJisseki)) %>
                            </label>
                        </td>
                        <%
                        For xIdxChohyo = 0 to apJissekiChohyoSoukan.RecordCnt - 1
                            Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "xIdxChohyo = " & xIdxChohyo, agblnDebugMode)
                        %>
                            <td class="cell_field" style="width:80px; text-align:center;">
                                <%
                                Dim xstrHyojiMark
                                If cLng(apJissekiChohyoSoukan.RecordTbl(P_CON_IDX_SOUKAN_JIKANBETSU + xIdxJisseki, xIdxChohyo)) = 1 Then
                                    xstrHyojiMark = "○"
                                else
                                    xstrHyojiMark = ""
                                End If
                                %>
                                <% cwStr(xstrHyojiMark) %>
                                <input type="hidden" id="idCheckRowCol_<% cwStr(xIdxJissekiWrite) %>_<% cwStr(xIdxChohyo) %>" value="<% cwStr(apJissekiChohyoSoukan.RecordTbl(P_CON_IDX_SOUKAN_JIKANBETSU + xIdxJisseki, xIdxChohyo)) %>" />
                            </td>
                        <%
                        Next
                        xIdxJissekiWrite = xIdxJissekiWrite + 1
                        %>
                    </tr>
                    <%
                Else
                    '表示なし（－）
                    Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "[×表示なし]xlngTorikomiFlagValue = " & xlngTorikomiFlagValue, agblnDebugMode)
                End If
            Next
            Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "作成終了", agblnDebugMode)
            %>
        </table>
        <input type="hidden" id="idChohyoShurui" value="<% cwStr(apJissekiChohyoSoukan.RecordCnt) %>" />
        <input type="hidden" id="idJissekiWrite" value="<% cwStr(xIdxJissekiWrite) %>" />
    </div>
    <%
End Sub

Function afGetJissekiCheck(byval vIdxJisseki, byval vlngTorikomiFlagValue)
'************************************************************************
'*  関数名      : afGetJissekiCheck()
'*  機能概要    : 売上実績とりこみの初期値設定（画面番号４）
'*  引数        : vIdxJisseki          ：MNT_売上ﾃﾞｰﾀ取込_取込ﾌﾗｸﾞから取得した値のIDX（フラグ部分のみ）
'*              : vlngTorikomiFlagValue：MNT_売上ﾃﾞｰﾀ取込_取込ﾌﾗｸﾞの該当帳票取込値
'*  備考        : 【修正POINT：実績項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'************************************************************************
    afGetJissekiCheck = ""
    Dim xstrChecked
    Dim xlngWorkValue
    Dim xIdx
    Dim xlngColNumber

    xstrChecked = ""
    'まず「売上ﾃﾞｰﾀ取込_取込ﾌﾗｸﾞ」の値をみて、１，２であれば「checked」とする
    Call csOutputLogDebug("afGetJissekiCheck(tourokuLoad_meisai.asp)", "取込ﾌﾗｸﾞの実績１または２か確認 vlngTorikomiFlagValue = " & vlngTorikomiFlagValue, agblnDebugMode)
    If cLng(vlngTorikomiFlagValue) = 1 or cLng(vlngTorikomiFlagValue) = 2 Then
        xstrChecked = "checked"
    End If

    '次に、「WM_売上ﾃﾞｰﾀ取込管理」からとってきたﾌﾗｸﾞ情報があれば上書（ただし「１」のときだけ。「２」は強制必須）
    Call csOutputLogDebug("afGetJissekiCheck(tourokuLoad_meisai.asp)", "実績値があればロード aplngDataCount = " & aplngDataCount, agblnDebugMode)
    If aplngDataCount <> 0 And cLng(vlngTorikomiFlagValue) = 1 Then
        Call csOutputLogDebug("afGetJissekiCheck(tourokuLoad_meisai.asp)", "実績あり vIdxJisseki = " & vIdxJisseki, agblnDebugMode)
        Select Case vIdxJisseki
            Case 0  '時間別
                xlngWorkValue = cLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_JIKAN_RCV, 0))
            Case 1  'メニュー別
                xlngWorkValue = cLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_MENUBETSU_RCV, 0))
            Case 2  '時間別メニュー
                xlngWorkValue = cLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_JIKANMENUJISSEKI_RCV, 0))
            Case 3  '客層別
                xlngWorkValue = cLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_KYAKUSOJISSEKI_RCV, 0))
            Case 4  '時間別客層
                xlngWorkValue = cLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_JIKAN_KYAKUSO, 0)) 
            Case 5  '支払明細
                xlngWorkValue = cLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_MEISAI_PAY, 0))
            Case 6  '値引明細
                xlngWorkValue = cLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_MEISAI_DISCOUNT, 0))
            Case 7  'チケット売上
                xlngWorkValue = cLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TICKETURIAGE, 0))
            Case 8  'クレジット売上
                xlngWorkValue = cLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_CREDITURIAGE, 0))
            Case 9  'テイクアウト売上
                xlngWorkValue = cLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_INOUT_RCV, 0))
            Case 10 '取消明細
                xlngWorkValue = cLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TORIKESHI, 0))
            Case 11 '売上速報
                xlngWorkValue = cLng(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_SOKUHOU, 0))
            Case Else
                xlngWorkValue = 1

        End Select
        If xlngWorkValue = 1 Then
            xstrChecked = "checked"
        Else
            xstrChecked = ""
        End If
    End If

    '完全新規（新規でコピー元なし）、可変の使用可能項目、初回の画面表示の場合、帳票設定の初期値が優先
    If aplngNewOrUpdMode = P_CON_DISPLAY_MODE_NEW And aplngCopyWithMode = 0 And _ 
       cLng(vlngTorikomiFlagValue) = 1 And _
       aplngJissekiDispCount = 1 Then
        xlngColNumber = vIdxJisseki + 4
        For xIdx = 0 To apJissekiChohyoSoukan.RecordCnt - 1
            If CLng(apJissekiChohyoSoukan.RecordTbl(xlngColNumber, xIdx)) = 1 Then 
                '一致したものがあれば、初期値チェックONOFFを上書き
                Select Case CLng(apJissekiChohyoSoukan.RecordTbl(P_CON_IDX_SOUKAN_INITVALUE, xIdx)) 
                    Case 0:
                        xstrChecked = ""
                    Case 1, 2:
                        xstrChecked = "checked"
                End Select
        End If
        Next
    End If

    afGetJissekiCheck = xstrChecked
End Function

Sub asCreateHtml_Master()
'************************************************************************
'*  関数名      : asCreateHtml_Master()
'*  機能概要    : マスタ取込設定画面出力（画面番号５）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xarrMasterCheck(7) 
    Dim xIdxWriteRow
    Dim xIdxMaster
    
    If aplngDataCount <> 0 Then
        xarrMasterCheck(0) = apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_MENUMASTER_RCV, 0)
        xarrMasterCheck(1) = apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_MENUBUMONMASTER_RCV, 0)
        xarrMasterCheck(2) = apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_KYAKUSOMASTER_RCV, 0)
        xarrMasterCheck(3) = apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_URIAGEMASTER_RCV, 0)
        xarrMasterCheck(4) = apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_NEBIKIMASTER_RCV, 0)
        xarrMasterCheck(5) = apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_CREDITMASTER_RCV, 0)
        xarrMasterCheck(6) = apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_URIAGETICKETMASTER_RCV, 0) 
        xarrMasterCheck(7) = apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_MENUGROUPMASTER_RCV, 0)    
    End If
    For xIdxMaster = 0 To 7 
        'フラグが「2」（必須）であれば、チェックON固定
        If cLng(apMaster.RecordTbl(xIdxMaster, 0)) = 2 Then
            xarrMasterCheck(xIdxMaster) = 1
        End If
        Call csOutputLogDebug("asCreateHtml_Master(tourokuLoad_meisai.asp)", "xarrMasterCheck 0 - 7 = " & xarrMasterCheck(xIdxMaster), agblnDebugMode)
    Next

    %>
    <div style="width:400px; position:relative; top:0px; left:0px;">
        <table class="tbl_radius tbl_border" style="width:75%">

            <tr>
                <td class="cell_header" style="text-align:center">取込対象データ種類</td>
            </tr>
            <%
            xIdxWriteRow = 0
            For xIdxMaster = 0 To P_CON_IDX_MASTER_SU - 1
                If cLng(apMaster.RecordTbl(xIdxMaster, 0)) = 1 Or cLng(apMaster.RecordTbl(xIdxMaster, 0)) = 2 Then
            %>
                <tr>
                    <td class="cell_field">
                        <% If cLng(apMaster.RecordTbl(xIdxMaster, 0)) = 1 Then %>
                            <input type="checkbox" id="idCheckMaster_<% cwStr(xIdxWriteRow) %>" <% cwStr(cfCompareToChecked(cStr(xarrMasterCheck(xIdxMaster)), "1")) %> />
                        <% Else %>
                            <input type="checkbox" id="idCheckMaster_<% cwStr(xIdxWriteRow) %>" disabled="disabled" checked />
                        <% End If %>
                        <label for="idCheckMaster_<% cwStr(xIdxWriteRow) %>">
                            <% cwStr(aparrDataName(P_CON_IDX_URIAGEJISSEKI_SU + xIdxMaster)) %>
                        </label>
                        <input type="hidden" id="idDBRow_<% cwStr(xIdxWriteRow) %>" value="<% cwStr(xIdxMaster) %>" />
                    </td>
                </tr>
            <%
                    xIdxWriteRow = xIdxWriteRow + 1
                End If
            Next
            %>

        </table>
        <input type="hidden" id="idMasterWrite" value="<% cwStr(xIdxWriteRow) %>" />

    </div>
    <%
End Sub

Sub asCreateHtml_Detail()
'************************************************************************
'*  関数名      : asCreateHtml_Detail()
'*  機能概要    : 詳細設定画面出力（画面番号６）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xlngCommon      'POS共通の設定数
    Dim xlngUnique      '導入企業固有の設定数
    Dim xlngCommonSetOnCount    '共通設定のフラグON個数（0の場合、表示不要となるため保持）
    Dim xlngUniqueSetOnCount    '個別設定のフラグON個数（0の場合、表示不要となるため保持）
    Dim xIdx
    Dim xIdx_j
    Dim xlngCommonRow
    Dim xlngUniqueRow
    Dim xIdxOption
    Dim xstrValue       'WM_売上ﾃﾞｰﾀ取込管理から取得した、該当項目の値（Longじゃない場合もあるため、strで取得）
    Dim xStrHour
    Dim xStrMin
    Dim xlngKigyoUse
    Dim xlngTanmatsuUse
    Dim xstrClassName_Table
    Dim xstrLabelTitle
    Dim xstrTextMaxLength
    Dim xstrClassName_Text
    Dim xstrPosKigyoCdLength
    Dim xstrPosKigyoCdClass
    Dim xblnDetailOutput
    Dim xstrClassName       '「ｻｰﾊﾞ優先ﾌﾗｸﾞ」,「ｻｰﾊﾞ優先ﾌﾗｸﾞ_詳細項目」か判断するためのクラス名を格納する
    Dim xstrOnClickShori    '「ｻｰﾊﾞ優先ﾌﾗｸﾞ」のみonclick処理を格納する
    Dim xstrDisplay         '「ｻｰﾊﾞ優先ﾌﾗｸﾞ」の"ASPIT上のマスタから取得"の値が「ｻｰﾊﾞ優先ﾌﾗｸﾞ_詳細項目」の有無により変わるため表示制御を行う
    Dim xstrLabelTitleKigyo 
    xlngCommon = -1
    xlngUnique = -1
    xlngCommonSetOnCount = 0
    xlngUniqueSetOnCount = 0
    For xIdx = 0 to apDetail.RecordCnt - 1
        Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "apDetail.RecordTbl(P_CON_IDX_DETAIL_KIGYOCD, xIdx) = " & apDetail.RecordTbl(P_CON_IDX_DETAIL_KIGYOCD, xIdx), agblnDebugMode)
        If cLng(apDetail.RecordTbl(P_CON_IDX_DETAIL_KIGYOCD, xIdx)) = 0 Then
            xlngCommon = xIdx
            For xIdx_j = P_CON_IDX_DETAIL_JIKANBETSUZEINUKI to P_CON_IDX_DETAIL_TECMENUFREESHUKEIKUBUN
                If cLng(apDetail.RecordTbl(xIdx_j, xIdx)) = 1 Then
                    '【16_083,18_034 TEC固有修正箇所】
                    'TECﾌﾘｰ*集計区分とTECﾒﾆｭｰ別ﾌﾘｰ集計区分は、メーカーCD依存で出力有無が決まるためカウントするか否かも判定する
                    Select Case xIdx_j
                        Case P_CON_IDX_DETAIL_TECFREE1SHUKEIKUBUN, P_CON_IDX_DETAIL_TECFREE2SHUKEIKUBUN, P_CON_IDX_DETAIL_TECFREE3SHUKEIKUBUN, P_CON_IDX_DETAIL_TECMENUFREESHUKEIKUBUN
                            If (aplngPosType <> P_CON_POSTYPE_TEC Or (aplngPosType = P_CON_POSTYPE_TEC And aplngMakerCd = P_CON_MAKERCODE_TEC)) Then
                                xlngCommonSetOnCount = xlngCommonSetOnCount + 1
                            End If
                        Case Else
                    xlngCommonSetOnCount = xlngCommonSetOnCount + 1
                    End Select
                End If
            Next        
        else
            xlngUnique = xIdx
            For xIdx_j = P_CON_IDX_DETAIL_JIKANBETSUZEINUKI to P_CON_IDX_DETAIL_TECMENUFREESHUKEIKUBUN
                If cLng(apDetail.RecordTbl(xIdx_j, xIdx)) = 1 Then
                    '【16_083,18_034 TEC固有修正箇所】
                    'TECﾌﾘｰ*集計区分とTECﾒﾆｭｰ別ﾌﾘｰ集計区分は、メーカーCD依存で出力有無が決まるためカウントするか否かも判定する
                    Select Case xIdx_j
                        Case P_CON_IDX_DETAIL_TECFREE1SHUKEIKUBUN, P_CON_IDX_DETAIL_TECFREE2SHUKEIKUBUN, P_CON_IDX_DETAIL_TECFREE3SHUKEIKUBUN, P_CON_IDX_DETAIL_TECMENUFREESHUKEIKUBUN
                            If (aplngPosType <> P_CON_POSTYPE_TEC Or (aplngPosType = P_CON_POSTYPE_TEC And aplngMakerCd = P_CON_MAKERCODE_TEC)) Then
                                xlngUniqueSetOnCount = xlngUniqueSetOnCount + 1
                            End If
                        Case Else
                    xlngUniqueSetOnCount = xlngUniqueSetOnCount + 1
                    End Select
                End If
            Next
        End If
    Next
    Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "xlngCommon, xlngUnique = " & xlngCommon & ", " & xlngUnique, agblnDebugMode)
    xIdx = 0
    xlngCommonRow = 0
    xlngUniqueRow = 0

    %>
    <div style="width:auto; position:relative; top:0px; left:0px;">
        <%
        xlngKigyoUse    = cLng(apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_POSKIGYOCDUSE, 0))
        xlngTanmatsuUse = cLng(apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_POSTANMATSUNOUSE, 0))
        '企業側の企業CD、店舗CD（端末番号）を設定する必要がある場合
        If xlngKigyoUse = 0 And xlngTanmatsuUse = 0 Then
            xstrClassName_Table = "nodisp"
        Else
            xstrClassName_Table = "tbl_radius tbl_border"
        End If

        %>
        <table id="idtblKigyoTanmatsu" class="<% cwSTr(xstrClassName_Table) %>" style="width:auto">
            <%
            'POS企業コードを入力する場合
            If xlngKigyoUse = 1 Then
                xstrLabelTitleKigyo ="POS企業コード"
                Select Case aplngPosType
                    Case P_CON_POSTYPE_TEC
                         xstrPosKigyoCdLength = "4"
                         xstrPosKigyoCdClass  = "txtNum4"
                    Case P_CON_POSTYPE_SUMAREG
                         xstrLabelTitleKigyo ="スマレジ契約ID"
                         xstrPosKigyoCdLength = "20"
                         xstrPosKigyoCdClass  = "txtAlphabet"
                    Case P_CON_POSTYPE_AIRREG
                         xstrLabelTitleKigyo ="AirレジAPIキー"
                         xstrPosKigyoCdLength = "13"
                         xstrPosKigyoCdClass  = "txtAlphabet"
                    Case Else
                         xstrPosKigyoCdLength = "8"
                         xstrPosKigyoCdClass  = "txtNum8"
                End Select
            %>
                <tr>
                    <td class="cell_header" style="width:200px;text-align:center;">
                        <label id="idlblPosKigyoCd"><% cwStr(xstrLabelTitleKigyo) %></label>
                    </td>
                    <td class="cell_field" style="text-align:left;">
                        <input type="text" id="idPosKigyoCd" maxlength="<% cwStr(xstrPosKigyoCdLength) %>" class="<% cwStr(xstrPosKigyoCdClass) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_POSKIGYOCD, 0)) %>"/>
                    </td>
                </tr>
            <%
            End If
            %>
                    
            <%
            'POS店舗コード（端末番号）を入力する場合
            If xlngTanmatsuUse = 1 Then
                Select Case aplngPosType
                    Case P_CON_POSTYPE_CXD
                        xstrLabelTitle      = "POS店舗コード"
                        xstrTextMaxLength   = "4"
                        xstrClassName_Text  = "txtNum4"
                    Case P_CON_POSTYPE_SHARP, P_CON_POSTYPE_FOODADDRESS
                        xstrLabelTitle      = "端末番号"
                        xstrTextMaxLength   = "13"
                        xstrClassName_Text  = "txtAlphabet"
                    Case P_CON_POSTYPE_SUMAREG
                        xstrLabelTitle      = "スマレジ店舗ID"
                         xstrTextMaxLength = "9"
                         xstrClassName_Text  = "txtNum9"
                    Case P_CON_POSTYPE_AIRREG
                        xstrLabelTitle      = "AirレジAPIトークン"
                         xstrTextMaxLength = "32"
                         xstrClassName_Text  = "txtAlphabet txtAirToken"
                    Case Else
                        xstrLabelTitle      = "POS店舗コード"
                        xstrTextMaxLength   = "4"
                        xstrClassName_Text  = "txtNum4"
                End Select            %>
                <tr>
                    <td class="cell_header" style="width:200px;text-align:center;">
                        <label id="idlblTanmatsuNo"><% cwStr(xstrLabelTitle) %></label>
                    </td>
                    <td class="cell_field" style="text-align:left">
                        <input type="text" id="idPosTanmatsuNo" maxlength="<% cwStr(xstrTextMaxLength) %>" class="<% cwStr(xstrClassName_Text) %>" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TANMATSU_NO, 0)) %>"/>
                        <input type="hidden" id="idhidTanmatsuNoCannotUse" value="<% cwStr(aplngValidateTanmatsuNo) %>" />
                    </td>
                </tr>
            <%
            End If
            %>
        </table>
        <%
        'POS企業コード、POS店舗コード（端末番号）を入れない場合、それぞれ項目のみ定義
        If xlngKigyoUse = 0 Then
            %>
            <input type="hidden" id="idPosKigyoCd" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_POSKIGYOCD, 0)) %>"/>
            <%
        End If
        If xlngTanmatsuUse = 0 Then
            %>
            <input type="hidden" id="idPosTanmatsuNo" value="<% cwStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TANMATSU_NO, 0)) %>"/>
            <%
        End If
        %>
        <br />

        <%
        If xlngCommonSetOnCount <> 0 Then
            '一般設定に対する描画（企業CD＝0の設定に対する描画）'
        %>
            <table id="idtblCommon" class="tbl_radius tbl_border" style="width:auto">
                <tr>
                    <td class="cell_header" style="width:200px;text-align:center;">
                        詳細設定項目名
                    </td>
                    <td class="cell_header" style="width:300px;text-align:center;">
                        詳細設定内容
                    </td>
                    <td class="cell_header" style="width:400px;text-align:center;">
                        用途概要
                    </td>
                </tr>
                <%
                Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "P_CON_IDX_DETAIL_SU = " & P_CON_IDX_DETAIL_SU, agblnDebugMode)
                For xIdx = 0 To P_CON_IDX_DETAIL_SU - 1
                    '【16_083,18_034 TEC固有修正箇所】
                    'TECﾌﾘｰ*集計区分とTECﾒﾆｭｰ別ﾌﾘｰ集計区分は、メーカーCD依存で出力有無が決まる
                    xblnDetailOutput = True
                    Select Case xIdx
                        '客層別税、客層別値引、TECﾌﾘｰ1～3集計区分、TECﾒﾆｭｰ別ﾌﾘｰ集計区分　※客層別単品値引・席料・サービス料は含んでません
                        Case P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUZEINUKI,P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUKAINEBIKI, _
                             P_CON_ARR_IDX_DETAIL_TECFREE1SHUKEIKUBUN,P_CON_ARR_IDX_DETAIL_TECFREE2SHUKEIKUBUN, _
                             P_CON_ARR_IDX_DETAIL_TECFREE3SHUKEIKUBUN,P_CON_ARR_IDX_DETAIL_TECMENUFREESHUKEIKUBUN
                            If Not(aplngPosType <> P_CON_POSTYPE_TEC Or (aplngPosType = P_CON_POSTYPE_TEC And aplngMakerCd = P_CON_MAKERCODE_TEC)) Then
                                xblnDetailOutput = False
                            End If
                    End Select
                    Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "[Common]xIdx = " & xIdx, agblnDebugMode)
                    Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "[Common]xblnDetailOutput = " & xblnDetailOutput, agblnDebugMode)
                    If cLng(apDetail.RecordTbl(xIdx + 2, xlngCommon)) = 1 And xblnDetailOutput Then
                        '表示が必要な場合、WORKから値をもってくる
                        xstrValue = afGetDetailValue(xIdx)
                        Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "[Common]xstrValue = " & xstrValue, agblnDebugMode)
                %>
                        <tr>
                            <td class="cell_field" >
                                <label id="idlblDetailCommon_<% cwStr(xlngCommonRow) %>">
                                    <% cwStr(aparrDetailName(xIdx)) %>
                                </label>
                                <input type="hidden" id="idDetailCommonTitle_<% cwStr(xlngCommonRow) %>" value="<% cwStr(aparrDetailName(xIdx)) %>" />
                                <input type="hidden" id="idDetailCommonStyle_<% cwStr(xlngCommonRow) %>" value="<% cwStr(aparrDetailStyle(xIdx)) %>" />
                                <input type="hidden" id="idDetailCommonSize_<% cwStr(xlngCommonRow)  %>" value="<% cwStr(aparrDetailSize(xIdx)) %>" />
                                <input type="hidden" id="idDetailCommonValue_<% cwStr(xlngCommonRow) %>" value="<% cwStr(xIdx) %>" />
                            </td>
                            <%
                            If cLng(aparrDetailStyle(xIdx)) = P_CON_DETAIL_TYPE_RADIO Then        'ラジオ
                                Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "radio", agblnDebugMode)

                                '「ｻｰﾊﾞ優先ﾌﾗｸﾞ」,「ｻｰﾊﾞ優先ﾌﾗｸﾞ_詳細項目」か判断するためのクラス名を変数に格納する
                                xstrClassName = ""
                                Select Case xIdx
                                Case P_CON_ARR_IDX_DETAIL_SERVERPRIORITY
                                    'ｻｰﾊﾞ優先ﾌﾗｸﾞ
                                    xstrClassName = "clsServerPriority"
                                Case P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_TAIKEI,P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_MEISHO,P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_GENKA
                                    'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系,ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称,ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価
                                    xstrClassName = "clsServerPriorityDetail"
                                Case P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC
                                    'TEC売上税抜計算
                                    xstrClassName = "clsTecUriageTaxCalc_Common"
                                Case P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC_HASU_KUBUN
                                    'TEC売上税抜計算端数処理区分
                                    xstrClassName = "clsTecUriageTaxCalcHasuKubun_Common"
                                End Select
                            %>
                                <td class="cell_field <%cwStr(xstrClassName)%>" style="text-align:center">
                                    <% 
                                    For xIdxOption = 0 to cLng(aparrDetailSize(xIdx)) - 1
                                        xstrOnClickShori = ""
                                        xstrDisplay = ""
                                        Select Case xIdx
                                        Case P_CON_ARR_IDX_DETAIL_SERVERPRIORITY  'ｻｰﾊﾞ優先ﾌﾗｸﾞ                                            
                                            'onclick処理を変数に格納する
                                            xstrOnClickShori = "asOnChangeServerPriority(" & xIdxOption & ")"
                                            
                                            If cLng(apDetail.RecordTbl(P_CON_IDX_DETAIL_SERVERPRIORITY_TAIKEI, xlngCommon)) = 0 And cLng(apDetail.RecordTbl(P_CON_IDX_DETAIL_SERVERPRIORITY_MEISHO, xlngCommon)) = 0 And cLng(apDetail.RecordTbl(P_CON_IDX_DETAIL_SERVERPRIORITY_GENKA, xlngCommon)) = 0 Then
                                                '詳細項目設定無し："ASPIT上のマスタから取得"の値が「2」のラジオボタンは非表示
                                                If xIdxOption = P_CON_SERVERPRIORITY_SERVER_DETAIL Then
                                                    xstrDisplay = "nodisp"
                                                End If
                                                '"ASPIT上のマスタから取得"を選択しているならば「P_CON_SERVERPRIORITY_SERVER」をセットする
                                                If xstrValue = CStr(P_CON_SERVERPRIORITY_SERVER_DETAIL) Then
                                                    xstrValue = Cstr(P_CON_SERVERPRIORITY_SERVER)
                                                End If
                                            Else
                                                '詳細項目設定有り："ASPIT上のマスタから取得"の値が「1」のラジオボタンは非表示
                                                If xIdxOption = P_CON_SERVERPRIORITY_SERVER Then
                                                    xstrDisplay = "nodisp"
                                                End If
                                                '"ASPIT上のマスタから取得"を選択しているならば「P_CON_SERVERPRIORITY_SERVER_DETAIL」をセットする
                                                If xstrValue = CStr(P_CON_SERVERPRIORITY_SERVER) Then
                                                    xstrValue = Cstr(P_CON_SERVERPRIORITY_SERVER_DETAIL)
                                                End If
                                            End If
                                        End Select
                                    %>
                                        <label for="idDetailCommon_<% cwStr(xlngCommonRow) %>_<% cwStr(xIdxOption) %>" class="<% cwStr(xstrDisplay) %>">
                                            <input type="radio" class="<%cwStr(xstrClassName)%>" name="idDetailCommon_<% cwStr(xlngCommonRow) %>" id="idDetailCommon_<% cwStr(xlngCommonRow) %>_<% cwStr(xIdxOption) %>" value="<% cwStr(xIdxOption) %>" <% cwStr(cfCompareToChecked(cStr(xIdxOption), xstrValue)) %> onclick='<%cwStr(xstrOnClickShori)%>'/>
                                            <% cwStr(aparrDetailContents(xIdx)(xIdxOption)) %>
                                        </label>
                                    <%
                                    Next
                                    %>
                                </td>
                            <%
                            ElseIf cLng(aparrDetailStyle(xIdx)) = P_CON_DETAIL_TYPE_TEXT Then   'TEXT
                                Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "TEXT", agblnDebugMode)
                            %>
                                <td class="cell_field" style="text-align:center">
                                    <input type="text" id="idDetailCommon_<% cwStr(xlngCommonRow) %>" maxlength="<% cwStr(aparrDetailSize(xIdx)) %>" class="txtAlphabet txt_100per" value="<% cwStr(xstrValue) %>"/>
                                </td>
                            <%
                            ElseIf cLng(aparrDetailStyle(xIdx)) = P_CON_DETAIL_TYPE_TEXTZENKAKU Then   'TEXT全角可
                                Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "TEXT全角", agblnDebugMode)
                            %>
                                <td class="cell_field" style="text-align:center">
                                    <input type="text" id="idDetailCommon_<% cwStr(xlngCommonRow) %>" maxlength="<% cwStr(aparrDetailSize(xIdx) / 2) %>" class="txt_100per" value="<% cwStr(xstrValue) %>"/>
                                </td>
                            <%
                            ElseIf cLng(aparrDetailStyle(xIdx)) = P_CON_DETAIL_TYPE_SELECT Then   '時分
                                Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "select", agblnDebugMode)
                                'xstrHour,xstrMinを設定
                                If cLng(len(xstrValue)) = 5 Then
                                    xstrHour = Mid(xstrValue, 1, 2)
                                    xstrMin  = Mid(xstrValue, 4, 2)
                                End If
                            %>
                                <td class="cell_field" style="text-align:center">
                                    <select id="idDetailCommonHour_<% cwStr(xlngCommonRow) %>" class="selNum2" >
                                        <%	Call csMakeNumberList2(0, 23, 2, xstrHour, "") %>
                                    </select>
                                    時
                                    <select id="idDetailCommonMin_<% cwStr(xlngCommonRow) %>" class="selNum2" >
                                        <%	Call csMakeNumberListStep(0, 30, 30, 2, xstrMin, "", True) %>
                                    </select>
                                    分
                                    <input type="hidden" id="idDetailCommon_<% cwStr(xlngCommonRow) %>" value="<% cwStr(xstrValue) %>"/>
                                </td>
                            <%
                            End If
                            %>
                            <td class="cell_field" >
                                <pre><% cwStr(aparrDetailMemo(xIdx)) %></pre>
                            </td>
                        </tr>
                <%
                        '書きだした行数を記憶
                        xlngCommonRow = xlngCommonRow + 1
                    End If
                Next
                %>
            </table>
        <%
        End If
        %>

        <br />
        
        <%
        If xlngUniqueSetOnCount <> 0 Then
            '企業個別設定の描画（企業CD≠0のデータに対して実施）'
        %>
            【ユーザー様特殊設定】
            <table id="idtblDetail" class="tbl_radius tbl_border" style="width:auto">
                <tr>
                    <td class="cell_header" style="width:200px;text-align:center;">
                        詳細設定項目名
                    </td>
                    <td class="cell_header" style="width:300px;text-align:center;">
                        詳細設定内容
                    </td>
                    <td class="cell_header" style="width:400px;text-align:center;">
                        用途概要
                    </td>
                </tr>
                <%
                For xIdx = 0 To P_CON_IDX_DETAIL_SU - 1
                    '【16_083,18_034 TEC固有修正箇所】
                    'TECﾌﾘｰ*集計区分とTECﾒﾆｭｰ別ﾌﾘｰ集計区分は、メーカーCD依存で出力有無が決まる
                    xblnDetailOutput = True
                    Select Case xIdx
                        '客層別税、客層別値引、TECﾌﾘｰ1～3集計区分、TECﾒﾆｭｰ別ﾌﾘｰ集計区分　※客層別単品値引・席料・サービス料は含んでません
                        Case P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUZEINUKI,P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUKAINEBIKI, _
                             P_CON_ARR_IDX_DETAIL_TECFREE1SHUKEIKUBUN,P_CON_ARR_IDX_DETAIL_TECFREE2SHUKEIKUBUN, _
                             P_CON_ARR_IDX_DETAIL_TECFREE3SHUKEIKUBUN,P_CON_ARR_IDX_DETAIL_TECMENUFREESHUKEIKUBUN
                            If Not(aplngPosType <> P_CON_POSTYPE_TEC Or (aplngPosType = P_CON_POSTYPE_TEC And aplngMakerCd = P_CON_MAKERCODE_TEC)) Then
                                xblnDetailOutput = False
                            End If
                    End Select
                    Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "[Unique]xIdx = " & xIdx, agblnDebugMode)
                    Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "[Unique]xblnDetailOutput = " & xblnDetailOutput, agblnDebugMode)
                    If cLng(apDetail.RecordTbl(xIdx + 2, xlngUnique)) = 1 And xblnDetailOutput Then
                        '表示が必要な場合、WORKから値をもってくる
                        xstrValue = afGetDetailValue(xIdx)
                %>
                        <tr>
                            <td class="cell_field" >
                                <label id="idlblDetailUnique_<% cwStr(xlngUniqueRow) %>">
                                <% cwStr(aparrDetailName(xIdx)) %>
                                </label>
                                <input type="hidden" id="idDetailUniqueTitle_<% cwStr(xlngUniqueRow) %>" value="<% cwStr(aparrDetailName(xIdx)) %>" />
                                <input type="hidden" id="idDetailUniqueStyle_<% cwStr(xlngUniqueRow) %>" value="<% cwStr(aparrDetailStyle(xIdx)) %>" />
                                <input type="hidden" id="idDetailUniqueSize_<% cwStr(xlngUniqueRow)  %>" value="<% cwStr(aparrDetailSize(xIdx)) %>" />
                                <input type="hidden" id="idDetailUniqueValue_<% cwStr(xlngUniqueRow) %>" value="<% cwStr(xIdx) %>" />
                            </td>
                            <%
                            If cLng(aparrDetailStyle(xIdx)) = P_CON_DETAIL_TYPE_RADIO Then        'ラジオ
                                Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "radio", agblnDebugMode)

                                '「ｻｰﾊﾞ優先ﾌﾗｸﾞ」,「ｻｰﾊﾞ優先ﾌﾗｸﾞ_詳細項目」か判断するためのクラス名を変数に格納する
                                xstrClassName = ""
                                Select Case xIdx
                                Case P_CON_ARR_IDX_DETAIL_SERVERPRIORITY
                                    'ｻｰﾊﾞ優先ﾌﾗｸﾞ
                                    xstrClassName = "clsServerPriority"
                                Case P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_TAIKEI,P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_MEISHO,P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_GENKA
                                    'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系,ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称,ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価
                                    xstrClassName = "clsServerPriorityDetail"
                                Case P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC
                                    'TEC売上税抜計算
                                    xstrClassName = "clsTecUriageTaxCalc_Unique"
                                Case P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC_HASU_KUBUN
                                    'TEC売上税抜計算端数処理区分
                                    xstrClassName = "clsTecUriageTaxCalcHasuKubun_Unique"
                                End Select
                            %>
                                <td class="cell_field <%cwStr(xstrClassName)%>" style="text-align:center">
                                    <%
                                    For xIdxOption = 0 to cLng(aparrDetailSize(xIdx)) - 1
                                        xstrOnClickShori = ""
                                        xstrDisplay = ""
                                        Select Case xIdx
                                        Case P_CON_ARR_IDX_DETAIL_SERVERPRIORITY  'ｻｰﾊﾞ優先ﾌﾗｸﾞ                                            
                                            'onclick処理を変数に格納する
                                            xstrOnClickShori = "asOnChangeServerPriority(" & xIdxOption & ")"
                                            
                                            If cLng(apDetail.RecordTbl(P_CON_IDX_DETAIL_SERVERPRIORITY_TAIKEI, xlngUnique)) = 0 And cLng(apDetail.RecordTbl(P_CON_IDX_DETAIL_SERVERPRIORITY_MEISHO, xlngUnique)) = 0 And cLng(apDetail.RecordTbl(P_CON_IDX_DETAIL_SERVERPRIORITY_GENKA, xlngUnique)) = 0 Then
                                                '詳細項目設定無し："ASPIT上のマスタから取得"の値が「2」のラジオボタンは非表示
                                                If xIdxOption = P_CON_SERVERPRIORITY_SERVER_DETAIL Then
                                                    xstrDisplay = "nodisp"
                                                End If
                                                '"ASPIT上のマスタから取得"を選択しているならば「P_CON_SERVERPRIORITY_SERVER」をセットする
                                                If xstrValue = CStr(P_CON_SERVERPRIORITY_SERVER_DETAIL) Then
                                                    xstrValue = Cstr(P_CON_SERVERPRIORITY_SERVER)
                                                End If
                                            Else
                                                '詳細項目設定有り："ASPIT上のマスタから取得"の値が「1」のラジオボタンは非表示
                                                If xIdxOption = P_CON_SERVERPRIORITY_SERVER Then
                                                    xstrDisplay = "nodisp"
                                                End If
                                                '"ASPIT上のマスタから取得"を選択しているならば「P_CON_SERVERPRIORITY_SERVER_DETAIL」をセットする
                                                If xstrValue = CStr(P_CON_SERVERPRIORITY_SERVER) Then
                                                    xstrValue = Cstr(P_CON_SERVERPRIORITY_SERVER_DETAIL)
                                                End If
                                            End If
                                        End Select
                                    %>
                                        <label for="idDetailUnique_<% cwStr(xlngUniqueRow) %>_<% cwStr(xIdxOption) %>" class="<% cwStr(xstrDisplay) %>">
                                            <input type="radio" class="<%cwStr(xstrClassName)%>" name="idDetailUnique_<% cwStr(xlngUniqueRow) %>" id="idDetailUnique_<% cwStr(xlngUniqueRow) %>_<% cwStr(xIdxOption) %>" value="<% cwStr(xIdxOption) %>" <% cwStr(cfCompareToChecked(cStr(xIdxOption), xstrValue)) %> onclick='<%cwStr(xstrOnClickShori)%>'/>
                                            <% cwStr(aparrDetailContents(xIdx)(xIdxOption)) %>
                                        </label>
                                    <%
                                    Next
                                    %>
                                </td>
                            <%
                            ElseIf cLng(aparrDetailStyle(xIdx)) = P_CON_DETAIL_TYPE_TEXT Then   'TEXT
                                Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "TEXT", agblnDebugMode)
                            %>
                                <td class="cell_field" style="text-align:center">
                                    <input type="text" id="idDetailUnique_<% cwStr(xlngUniqueRow) %>" maxlength="<% cwStr(aparrDetailSize(xIdx)) %>" class="txtAlphabet txt_100per" value="<% cwStr(xstrValue) %>"/>
                                </td>
                            <%
                            ElseIf cLng(aparrDetailStyle(xIdx)) = P_CON_DETAIL_TYPE_TEXTZENKAKU Then   'TEXT(全角可)
                                Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "TEXT全角", agblnDebugMode)
                            %>
                                <td class="cell_field" style="text-align:center">
                                    <input type="text" id="idDetailUnique_<% cwStr(xlngUniqueRow) %>" maxlength="<% cwStr(aparrDetailSize(xIdx) / 2) %>" class="txt_100per" value="<% cwStr(xstrValue) %>"/>
                                </td>
                            <%
                            ElseIf cLng(aparrDetailStyle(xIdx)) = P_CON_DETAIL_TYPE_SELECT Then   '時分
                                Call csOutputLogDebug("asCreateHtml_UriageJisseki(tourokuLoad_meisai.asp)", "select", agblnDebugMode)
                                'xstrHour,xstrMinを設定
                                If cLng(len(xstrValue)) = 5 Then
                                    xstrHour = Mid(xstrValue, 1, 2)
                                    xstrMin  = Mid(xstrValue, 4, 2)
                                End If
                            %>
                                <td class="cell_field" style="text-align:center">
                                    <select id="idDetailUniqueHour_<% cwStr(xlngUniqueRow) %>" class="selNum2" >
                                        <%	Call csMakeNumberList2(0, 23, 2, xstrHour, "") %>
                                    </select>
                                    時
                                    <select id="idDetailUniqueMin_<% cwStr(xlngUniqueRow) %>" class="selNum2" >
                                        <%	Call csMakeNumberListStep(0, 30, 30, 2, xstrMin, "", True) %>
                                    </select>
                                    分
                                    <input type="hidden" id="idDetailUnique_<% cwStr(xlngUniqueRow) %>" value=""/>
                                </td>
                            <%
                            End If
                            %>
                            <td class="cell_field" >
                                <pre><% cwStr(aparrDetailMemo(xIdx)) %></pre>
                            </td>
                        </tr>
                <%
                        '書きだした行数を記憶
                        xlngUniqueRow = xlngUniqueRow + 1
                    End If
                Next
                %>
            </table>
        <%
        End If
        %>

        <br />

        <input type="hidden" id="idCommonRow" value="<% cwStr(xlngCommonRow) %>" />
        <input type="hidden" id="idUniqueRow" value="<% cwStr(xlngUniqueRow) %>" />
    </div>
    <%
End Sub

Function afGetDetailValue(byval vIdx)
'************************************************************************
'*  関数名      : afGetDetailValue()
'*  機能概要    : WM_売上ﾃﾞｰﾀ取込管理から値を取得（詳細用）
'*  引数        : vIdx：MNT_売上ﾃﾞｰﾀ取込_詳細ﾌﾗｸﾞの要素順
'*  備考        : 【修正POINT：詳細項目追加】
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 17.11.21 No.17_067 TEC_POS サーバ優先時の仕様変更(s-721) by 吉村み
'*              : Rev 18.7.6   No.18_031 CXD値引連携、No.18_034 売上データDL②対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'*              : Rev 20.10.13 No.182 POSCUBE日報とASPIT日報の差異解消の改修（s-1077） by 松尾
'*              : Rev 25.11.6  V2A9-1245 総売上金額算出方法の仕様改修について（s-1421） by 森口
'************************************************************************
    Dim xstrDetailValue

    afGetDetailValue = ""

    'vIdx（MNT_売上ﾃﾞｰﾀ取込_詳細ﾌﾗｸﾞの項目順）で分岐
    '※先頭のPOS種別、企業CDが無いため２つずれていることに注意
    Select Case vIdx
        Case P_CON_ARR_IDX_DETAIL_JIKANBETSUZEINUKI         
            '時間別税抜ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TIME_TAX, 0))
        Case P_CON_ARR_IDX_DETAIL_JIKANBETSUTANNEBIKI       
            '時間別単品値引ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TIME_DISCOUNTSEPARATE, 0))
        Case P_CON_ARR_IDX_DETAIL_JIKANBETSUKAINEBIKI       
            '時間別値引ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TIME_DISCOUNTPAY, 0))
        Case P_CON_ARR_IDX_DETAIL_JIKANBETSUSEKIRYO         
            '時間別席料ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TIME_SEATCHARGE, 0))
        Case P_CON_ARR_IDX_DETAIL_JIKANBETSUSERVICE         
            '時間別ｻｰﾋﾞｽ料ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TIME_SERVICE, 0))
        Case P_CON_ARR_IDX_DETAIL_MENUBETSUZEINUKI          
            'ﾒﾆｭｰ別税ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_MENU_TAX, 0))
        Case P_CON_ARR_IDX_DETAIL_MENUBESTUTANNEBIKI        
            'ﾒﾆｭｰ別単品値引ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_MENU_DISCOUNTSEPARATE, 0))
        Case P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUZEINUKI       
            '客層別税ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_KYAKU_TAX, 0))
        Case P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUTANNEBIKI     
            '客層別単品値引ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_KYAKU_DISCOUNTSEPARATE, 0))
        Case P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUKAINEBIKI     
            '客層別値引ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_KYAKU_DISCOUNTPAY, 0))
        Case P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUSEKIRYO       
            '客層別席料ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_KYAKU_SEATCHARGE, 0))
        Case P_CON_ARR_IDX_DETAIL_KYAKUSOBETSUSERVICE       
            '客層別ｻｰﾋﾞｽ料ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_KYAKU_SERVICE, 0))
        Case P_CON_ARR_IDX_DETAIL_TICKETZEINUKI             
            'ﾁｹｯﾄ税抜ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TICKETTAX, 0))
        Case P_CON_ARR_IDX_DETAIL_KOBETSUTORIKOMI           
            '個別取込ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_KOBETSUTORIKOMI, 0))
        Case P_CON_ARR_IDX_DETAIL_KOBETSUPATH               
            '個別企業受信ﾊﾟｽ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_KOBETSUKIGYOPATH, 0))
        Case P_CON_ARR_IDX_DETAIL_TENPOSFLAG                
            'ﾃﾝﾎﾟｽﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TENPOS, 0))
        Case P_CON_ARR_IDX_DETAIL_NECACTKUBUN               
            'NECACT部門使用区分
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_NECACTUSE, 0))
        Case P_CON_ARR_IDX_DETAIL_TAKEOUTMENUBASECD         
            'ﾃｲｸｱｳﾄ用ﾒﾆｭｰCD
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TAKEOUT_MENUCD, 0))
        Case P_CON_ARR_IDX_DETAIL_TAKEOUTMENUSWAPCD         
            'ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換CD
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TAKEOUT_REPLACECD, 0))
        Case P_CON_ARR_IDX_DETAIL_TAKEOUTMENUSWAPNAME       
            'ﾃｲｸｱｳﾄ用ﾒﾆｭｰ置換名称
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TAKEOUT_MENUNAME, 0))
        Case P_CON_ARR_IDX_DETAIL_EIGYOBIGASSAN             
            '営業日合算ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_EIGYOBI_GASSAN, 0))
        Case P_CON_ARR_IDX_DETAIL_TENPOMENUFETCH            
            '店舗ﾒﾆｭｰ取込方法
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_WAYOF_MENURCV, 0))
        Case P_CON_ARR_IDX_DETAIL_KOBETSUMAILADDRESS        
            '個別結果送信ﾒｰﾙｱﾄﾞﾚｽ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_KOBETSUMAILADDRESS, 0))
        Case P_CON_ARR_IDX_DETAIL_OVERWRITEFLAG             
            '上書ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_OVERWRITE, 0))
        Case P_CON_ARR_IDX_DETAIL_MENUDIFF                  
            'ﾒﾆｭｰﾏｽﾀ差分ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_MENUMASTER_DIFF, 0))
        Case P_CON_ARR_IDX_DETAIL_NEC401NEBIKI              
            'NEC合計値引401取込ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_NEC401DISCOUNT, 0))
        Case P_CON_ARR_IDX_DETAIL_MENUCD_SHUTOKUMOTO_KUBUN  
            'ﾒﾆｭｰCD取得元区分
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_MENUCD_SHUTOKUMOTO_KUBUN, 0))
        Case P_CON_ARR_IDX_DETAIL_SERVERPRIORITY            
            'ｻｰﾊﾞ優先ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_SERVERPRIORITY, 0))
        Case P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_TAIKEI     
            'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ体系
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_FUKA_SERVERPRIORITY_TAIKEI, 0))
        Case P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_MEISHO     
            'ｻｰﾊﾞ優先ﾌﾗｸﾞ_ﾒﾆｭｰ名称
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_FUKA_SERVERPRIORITY_MEISHO, 0))
        Case P_CON_ARR_IDX_DETAIL_SERVERPRIORITY_GENKA      
            'ｻｰﾊﾞ優先ﾌﾗｸﾞ_原価
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_FUKA_SERVERPRIORITY_GENKA, 0))
        Case P_CON_ARR_IDX_DETAIL_EIGYOKAISHITIME           
            '営業開始時刻
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_OPENTIME, 0))
        Case P_CON_ARR_IDX_DETAIL_EIGYOKAISHIKUBUN          
            '営業時刻区分
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_OPENTIME_KUBUN, 0))
        Case P_CON_ARR_IDX_DETAIL_SHOHIZEIHASUSHORI         
            '消費税端数処理区分
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_TANMATSU_TAX_HASU, 0))
        Case P_CON_ARR_IDX_DETAIL_TECFREE1SHUKEIKUBUN       
            'TECﾌﾘｰ1集信区分
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TEC_FREE1_KUBUN, 0))
        Case P_CON_ARR_IDX_DETAIL_TECFREE2SHUKEIKUBUN       
            'TECﾌﾘｰ2集信区分
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TEC_FREE2_KUBUN, 0))
        Case P_CON_ARR_IDX_DETAIL_TECFREE3SHUKEIKUBUN       
            'TECﾌﾘｰ3集信区分
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TEC_FREE3_KUBUN, 0))
        Case P_CON_ARR_IDX_DETAIL_TECMENUFREESHUKEIKUBUN    
            'TECﾒﾆｭｰ別ﾌﾘｰ集信区分
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TEC_MENU_FREE_KUBUN, 0))
        Case P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC       
            'TEC売上税抜計算
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TEC_URIAGE_TAX_CALC, 0))
        Case P_CON_ARR_IDX_DETAIL_TEC_URIAGE_TAX_CALC_HASU_KUBUN       
            'TEC売上税抜計算端数処理区分
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TEC_URIAGE_TAX_CALC_HASU_KUBUN, 0))
        Case P_CON_ARR_IDX_DETAIL_POSCUBE_REDUCED_TAX_RATE_FLAG       
            'poscube軽減税率対応ﾌﾗｸﾞ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_POSCUBE_REDUCED_TAX_RATE_FLAG, 0))
        Case P_CON_ARR_IDX_DETAIL_URIAGE_BASE_DATETIME
            '売上日判断基準日時
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_URIAGE_BASE_DATETIME, 0))
        Case P_CON_ARR_IDX_DETAIL_TANPIN_DISCOUNT_FLAG
            '日報単品値引フラグ
            xstrDetailValue = cStr(apMeisaiDBResult.RecordTbl(P_CON_IDX_KANRI_TANPIN_DISCOUNT_FLAG, 0))

    End Select
    afGetDetailValue = xstrDetailValue
End Function

Sub asCreateHtml_UriageKubun()
'************************************************************************
'*  関数名      : asCreateHtml_UriageKubun()
'*  機能概要    : 売上区分設定画面出力（画面番号７）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xIdxTicket
    Dim xIdxRadio
    Dim xstrScopeOfNumber
    Dim xlngKagen
    Dim xlngJyogen
    Dim xlngTicketUse
    Dim xlngRenkeiUse

    xlngRenkeiUse = cLng(apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_URIAGERENKEI, 0))

    If aplngTenpoCd <> 0 Then
        xlngKagen     = cLng(apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_URIAGEKAGEN , 0))
        xlngJyogen    = cLng(apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_URIAGEJYOGEN , 0))
        xlngTicketUse = cLng(apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_URIAGETICKETUSE, 0))
    Else
        xlngKagen     = P_CON_URIAGEKUBUN_CD_MIN
        xlngJyogen    = P_CON_URIAGEKUBUN_CD_MAX
        xlngTicketUse = 1
    End If
    xstrScopeOfNumber = ""
    If xlngKagen < xlngJyogen Then
        xstrScopeOfNumber = "　　※Noは" & cStr(xlngKagen) & "～" & cStr(xlngJyogen) & "まで指定可能"
    End If

    %>

        <div style="width:100%;">
            <table class="tbl_radius tbl_border">
            <tbody id="tbodyMeisai_InsertRecord">
                <% 'テーブルのヘッダ' %>
                <% 
                    '外部有無、チケット有無によりcolspanがことなる
                    Dim xColspan
                    xColspan = 6    '基本は「6」
                    '外部連携が無い場合は「1」減らす
                    if xlngRenkeiUse <> 2 then
                        xColspan = xColspan - 1
                    end if 
                    'チケットの使用が無い場合は「1」減らす
                    if xlngTicketUse = 0 then
                        xColspan = xColspan - 1
                    end if 

                %>
                <tr>
                    <td colspan="<% cwStr(xColspan) %>" class="cell_header" style="text-align:center;">
                        売上区分設定
                    </td>
                </tr>
                <tr>
                    <td class="cell_header" style="width:45px ;text-align:center;">No</td>
                    <td class="cell_header" style="width:250px;text-align:center;">名称</td>
                    <td class="cell_header" style="width:550px;text-align:center;">売上区分</td>
                    <%
                    If xlngTicketUse = 1 Then
                    %>
                    <td class="cell_header" style="width:120px;text-align:center;">売上チケット</td>
                    <%
                    End If
                    %>
                    <td class="cell_header" style="width:80px ;text-align:center;">優先順位</td>
                    <%
                    If xlngRenkeiUse = 2 Then
                    %>
                    <td class="cell_header" style="width:100px;text-align:center;">外部システム<br />連携コード</td>
                    <%
                    End If
                    %>
                </tr>
                <%
                Dim xIdx
                Dim xstrUriageKubunCd
                Dim xstrUriageKubun
                Dim xlngGetFrom
                Dim xlngEditable
                Dim xstrUriageKubunCdPre
                Dim xstrDisabled
                Dim xlngOutputRowCount
                Dim xarrUriageKubunName(6)

                xstrUriageKubunCdPre = ""
                xlngOutputRowCount = 0
                For xIdx = 0 to apWorkUriageKubun.RecordCnt - 1
                    xstrUriageKubunCd = cStr(apWorkUriageKubun.RecordTbl(P_CON_IDX_URIWK_KUBUN_RENKEI_URIAGEKUBUNCD, xIdx))
                    xstrUriageKubun   = cStr(apWorkUriageKubun.RecordTbl(P_CON_IDX_URIWK_KUBUN_RENKEI_URIAGEKUBUN, xIdx))
                    xlngGetFrom       = cLng(apWorkUriageKubun.RecordTbl(P_CON_IDX_URIWK_KUBUN_RENKEI_GETFROM, xIdx))
                    xlngEditable      = cLng(apWorkUriageKubun.RecordTbl(P_CON_IDX_URIWK_KUBUN_RENKEI_EDITABLE, xIdx))
                    Call csOutputLogDebug("asCreateHtml_UriageKubun(tourokuLoad_meisai.asp)", "xstrUriageKubunCd:" & xstrUriageKubunCd, agblnDebugMode)
                    Call csOutputLogDebug("asCreateHtml_UriageKubun(tourokuLoad_meisai.asp)", "xstrUriageKubun  :" & xstrUriageKubun, agblnDebugMode)
                    Call csOutputLogDebug("asCreateHtml_UriageKubun(tourokuLoad_meisai.asp)", "xlngGetFrom      :" & xlngGetFrom, agblnDebugMode)
                    If xlngEditable = P_CON_EDITABLE_OK Then
                        xstrDisabled = ""
                    Else
                        xstrDisabled = "disabled"
                    End If
                    If xstrUriageKubunCdPre = xstrUriageKubunCd Then
                        '前行とおなじ「売上区分」のデータは出力しない
                    Else
                    %>
                    <tr>
                        <td class="cell_field cell_center">
                            <% If xlngEditable = P_CON_EDITABLE_OK Then %>
                                <input type="text" id="idNumber_<% cwStr(xlngOutputRowCount) %>" class="txtNum4" maxlength="2" value="<% cwStr(apWorkUriageKubun.RecordTbl(P_CON_IDX_URIWK_KUBUN_RENKEI_URIAGEKUBUNCD, xIdx)) %>" />
                            <% Else %>
                                <label><% cwStr(apWorkUriageKubun.RecordTbl(P_CON_IDX_URIWK_KUBUN_RENKEI_URIAGEKUBUNCD, xIdx)) %></label>
                                <input type="hidden" id="idNumber_<% cwStr(xlngOutputRowCount) %>" value="<% cwStr(apWorkUriageKubun.RecordTbl(P_CON_IDX_URIWK_KUBUN_RENKEI_URIAGEKUBUNCD, xIdx)) %>" />
                            <% End If %>
                            <input type="hidden" id="idEditable_<% cwStr(xlngOutputRowCount) %>" value="<% cwStr(xlngEditable) %>" />
                        </td>
                        <td class="cell_field">
                            <input type="text" id="idName_<% cwStr(xlngOutputRowCount) %>" class="txt_100per" maxlength="20" value="<% cwStr(apWorkUriageKubun.RecordTbl(P_CON_IDX_URIWK_KUBUN_RENKEI_SHIHARAINAME, xIdx)) %>" <% cwStr(xstrDisabled) %> />
                        </td>
                        <td class="cell_field cell_center">
                            <%
                            For xIdxRadio = P_CON_URIAGE_KUBUN_MIN to P_CON_URIAGE_KUBUN_MAX
                            %>
                                <label for="idKubun<% cwStr(xIdxRadio) %>_<% cwStr(xlngOutputRowCount) %>" id="idKubunLabel<% cwStr(xIdxRadio) %>_<% cwStr(xlngOutputRowCount) %>">
                                    <input type="radio" name="idKubun_<% cwStr(xlngOutputRowCount) %>" id="idKubun<% cwStr(xIdxRadio) %>_<% cwStr(xlngOutputRowCount) %>" <% cwStr(cfCompareToChecked(cStr(xIdxRadio), xstrUriageKubun)) %> value="<% cwStr(xIdxRadio) %>" <% cwStr(xstrDisabled) %> />
                                    <% cwStr(aparrUriageKubunName(xIdxRadio)) %>
                                </label>
                            <%
                            Next
                            %>
                        </td>
                        <%
                        If xlngTicketUse = 1 Then
                        %>
                        <td class="cell_field cell_center">
                            <select id="idTicket_<% cwStr(xlngOutputRowCount) %>" <% cwStr(xstrDisabled) %> >
                                <option value="0">選択なし</option>
                                <%
                                    For xIdxTicket = 0 To apUsableTicket.RecordCnt - 1
                                %>
                                        <option value="<% cwStr(apUsableTicket.RecordTbl(P_CON_IDX_TICKET_TICKETCD, xIdxTicket)) %>" <% cwStr(cfCompareToSelected(apWorkUriageKubun.RecordTbl(P_CON_IDX_URIWK_KUBUN_RENKEI_TICKETCD, xIdx), apUsableTicket.RecordTbl(P_CON_IDX_TICKET_TICKETCD, xIdxTicket))) %>>
                                            <% cwStr(apUsableTicket.RecordTbl(P_CON_IDX_TICKET_NAME, xIdxTicket)) %>
                                        </option>
                                <%
                                    Next
                                %>
                            </select>
                        </td>
                        <%
                        End If

                        '「99」の場合は空白設定
                        Dim xstrSetPriorityValue
                        xstrSetPriorityValue = apWorkUriageKubun.RecordTbl(P_CON_IDX_HIKIWK_KUBUN_RENKEI_PRIORITY, xIdx)
                        If xstrSetPriorityValue = "99" Then
                            xstrSetPriorityValue = ""
                        End If
                        %>
                        <td class="cell_field cell_center">
                            <input type="text" id="idPriority_<% cwStr(xlngOutputRowCount) %>" class="txtNum4 txt_right" maxlength="2" value="<% cwStr(xstrSetPriorityValue) %>" <% cwStr(xstrDisabled) %> />
                        </td>
                        <%
                        If xlngRenkeiUse = 2 Then
                        %>
                        <td class="cell_field">
                            <input type="text" id="idGaibu_<% cwStr(xlngOutputRowCount) %>" class="txt_100per" maxlength="20" value="<% cwStr(apWorkUriageKubun.RecordTbl(P_CON_IDX_URIWK_KUBUN_RENKEI_GAIBUCD, xIdx)) %>" <% cwStr(xstrDisabled) %> />
                        </td>
                        <%
                        End If
                        %>
                    </tr>
                    <%
                        '出力行数＋１
                        xlngOutputRowCount = xlngOutputRowCount + 1
                    End If
                    %>
                <%
                    '出力売上区分保持
                    xstrUriageKubunCdPre = xstrUriageKubunCd
                Next
                %>
            </tbody>
            </table>
            <br />
            <div style="float:left">
                <% cwStr(xstrScopeOfNumber) %>
            <% If aplngTenpoCd = 0 Then %>
                <br />
                <span style="margin-bottom:10px;text-align:center"><% cwStr(P_CON_KUBUN_GAMEN_MESSAGE_ZENTEN) %></span>
            <% End If %>
            </div>
            <div class="clearfix" style="width:1000px;text-align:right;">
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_ADD_ROW) %>" name="imgBtnAddLineUriage" class="img_button" onclick="afAddRowUriage()">
            </div>
 
            <% '行追加用のベース記載' %>
	        <table class="nodisp">
	        <tbody id="tbodyBase_InsertRecord">
                <tr>
                    <td class="cell_field cell_center">
                        <input type="text" class="idNumber txtNum4" maxlength="2" value="" />
                        <input type="hidden" class="idEditable" value="<% cwStr(P_CON_EDITABLE_OK) %>" />
                    </td>
                    <td class="cell_field">
                        <input type="text" class="idName txt_100per" maxlength="20" value="" />
                    </td>
                    <td class="cell_field cell_center">
                        <%
                        For xIdxRadio = P_CON_URIAGE_KUBUN_MIN to P_CON_URIAGE_KUBUN_MAX
                        %>
                            <label for="idKubun<% cwStr(xIdxRadio) %>" class="idKubunLabel<% cwStr(xIdxRadio) %>">
                                <input type="radio" name="idKubun" class="idKubun<% cwStr(xIdxRadio) %>" value="<% cwStr(xIdxRadio) %>" <% cwStr(cfCompareToChecked(xIdxRadio, P_CON_URIAGE_KUBUN_MIN)) %> />
                                <% cwStr(aparrUriageKubunName(xIdxRadio)) %>
                            </label>
                        <%
                        Next
                        %>
                    </td>
                    <%
                    If xlngTicketUse = 1 Then
                    %>
                    <td class="cell_field cell_center">
                        <select class="idTicket" >
                            <option value="0">選択なし</option>
                            <%
                                For xIdxTicket = 0 To apUsableTicket.RecordCnt - 1
                            %>
                                    <option value="<% cwStr(apUsableTicket.RecordTbl(P_CON_IDX_TICKET_TICKETCD, xIdxTicket)) %>">
                                        <% cwStr(apUsableTicket.RecordTbl(P_CON_IDX_TICKET_NAME, xIdxTicket)) %>
                                    </option>
                            <%
                                Next
                            %>
                        </select>
                    </td>
                    <%
                    End If
                    %>
                    <td class="cell_field cell_center">
                        <input type="text" class="idPriority txtNum4 txt_right" maxlength="2" value="" />
                    </td>
                    <%
                    If xlngRenkeiUse = 2 Then
                    %>
                    <td class="cell_field">
                        <input type="text" class="idGaibu txt_100per" maxlength="20" value="" />
                    </td>
                    <%
                    End If
                    %>
                </tr>
	        </tbody>
            </table>

            <% '「売上区分」に関する処理用値の渡し' %>
            <input type="hidden" id="idUriageRowCount" value="<% cwStr(xlngOutputRowCount) %>" />
            <input type="hidden" id="idUriageKagen"    value="<% cwStr(xlngKagen) %>" />
            <input type="hidden" id="idUriageJyogen"   value="<% cwStr(xlngJyogen) %>" />
            <input type="hidden" id="idTicketUse"      value="<% cwStr(xlngTicketUse) %>" />
            <input type="hidden" id="idGaibuRenkei"    value="<% cwStr(xlngRenkeiUse) %>" />
        </div>
    <%
End Sub

Sub asCreateHtml_NebikiKubun()
'************************************************************************
'*  関数名      : asCreateHtml_NebikiKubun()
'*  機能概要    : 値引区分設定画面出力（画面番号８）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    Dim xIdxTicket
    Dim xIdxRadio
    Dim xstrScopeOfNumber
    Dim xlngKagen
    Dim xlngJyogen
    Dim xlngTicketUse
    Dim xlngRenkeiUse

    xlngRenkeiUse = cLng(apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_NEBIKIRENKEI, 0))

    If aplngTenpoCd <> 0 Then
        xlngKagen     = cLng(apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_NEBIKIKAGEN , 0))
        xlngJyogen    = cLng(apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_NEBIKIJYOGEN , 0))
        xlngTicketUse = cLng(apPosTypeInformation.RecordTbl(P_CON_IDX_FORMAT_NEBIKITICKETUSE, 0))
    Else
        xlngKagen     = P_CON_NEBIKIKUBUN_CD_MIN
        xlngJyogen    = P_CON_NEBIKIKUBUN_CD_MAX
        xlngTicketUse = 1
    End If

    xstrScopeOfNumber = ""
    If xlngKagen < xlngJyogen Then
        xstrScopeOfNumber = "　　※Noは" & cStr(xlngKagen) & "～" & cStr(xlngJyogen) & "まで指定可能"
    End If

    %>
        <div style="width:100%;">
            <table class="tbl_radius tbl_border">
            <tbody id="tbodyMeisai_InsertRecord">
                <% 'テーブルのヘッダ' %>
                <% 
                    '外部有無、チケット有無によりcolspanがことなる
                    Dim xColspan
                    xColspan = 6    '基本は「6」
                    '外部連携が無い場合は「1」減らす
                    if xlngRenkeiUse <> 2 then
                        xColspan = xColspan - 1
                    end if 
                    'チケットの使用が無い場合は「1」減らす
                    if xlngTicketUse = 0 then
                        xColspan = xColspan - 1
                    end if 

                %>
                <tr>
                    <td colspan="<% cwStr(xColspan) %>" class="cell_header" style="text-align:center;">
                        値引区分設定
                    </td>
                </tr>
                <tr>
                    <td class="cell_header" style="width:45px ;text-align:center;">No</td>
                    <td class="cell_header" style="width:250px;text-align:center;">名称</td>
                    <td class="cell_header" style="width:300px;text-align:center;">値引区分</td>
                    <%
                    If xlngTicketUse = 1 Then
                    %>
                    <td class="cell_header" style="width:120px;text-align:center;">値引チケット</td>
                    <%
                    End If
                    %>
                    <td class="cell_header" style="width:80px ;text-align:center;">優先順位</td>
                    <%
                    If xlngRenkeiUse = 2 Then
                    %>
                    <td class="cell_header" style="width:100px;text-align:center;">外部システム<br />連携コード</td>
                    <%
                    End If
                    %>
                </tr>
                <%
                Dim xIdx
                Dim xstrNebikiKubunCd
                Dim xstrNebikiKubun
                Dim xlngGetFrom
                Dim xlngEditable
                Dim xstrNebikiKubunCdPre
                Dim xstrDisabled
                Dim xlngOutputRowCount
                xstrNebikiKubunCdPre = ""
                xlngOutputRowCount = 0
                For xIdx = 0 to apWorkNebikiKubun.RecordCnt - 1
                    xstrNebikiKubunCd = cStr(apWorkNebikiKubun.RecordTbl(P_CON_IDX_HIKIWK_KUBUN_RENKEI_NEBIKIKUBUNCD, xIdx))
                    xstrNebikiKubun   = cStr(apWorkNebikiKubun.RecordTbl(P_CON_IDX_HIKIWK_KUBUN_RENKEI_NEBIKIKUBUN, xIdx))
                    xlngGetFrom       = cLng(apWorkNebikiKubun.RecordTbl(P_CON_IDX_HIKIWK_KUBUN_RENKEI_GETFROM, xIdx))
                    xlngEditable      = cLng(apWorkNebikiKubun.RecordTbl(P_CON_IDX_HIKIWK_KUBUN_RENKEI_EDITABLE, xIdx))
                    Call csOutputLogDebug("asCreateHtml_NebikiKubun(tourokuLoad_meisai.asp)", "xstrNebikiKubunCd:" & xstrNebikiKubunCd, agblnDebugMode)
                    Call csOutputLogDebug("asCreateHtml_NebikiKubun(tourokuLoad_meisai.asp)", "xstrNebikiKubun  :" & xstrNebikiKubun, agblnDebugMode)
                    Call csOutputLogDebug("asCreateHtml_NebikiKubun(tourokuLoad_meisai.asp)", "xlngGetFrom      :" & xlngGetFrom, agblnDebugMode)
                    If xlngEditable = P_CON_EDITABLE_OK Then
                        xstrDisabled = ""
                    Else
                        xstrDisabled = "disabled"
                    End If
                    If xstrNebikiKubunCdPre = xstrNebikiKubunCd Then
                        '前行とおなじ「値引区分」のデータは出力しない
                    Else
                    %>
                    <tr>
                        <td class="cell_field cell_center">
                            <% If xlngEditable = P_CON_EDITABLE_OK Then %>
                                <input type="text" id="idNumber_<% cwStr(xlngOutputRowCount) %>" class="txtNum4" maxlength="2" value="<% cwStr(apWorkNebikiKubun.RecordTbl(P_CON_IDX_HIKIWK_KUBUN_RENKEI_NEBIKIKUBUNCD, xIdx)) %>" />
                            <% Else %>
                                <label><% cwStr(apWorkNebikiKubun.RecordTbl(P_CON_IDX_HIKIWK_KUBUN_RENKEI_NEBIKIKUBUNCD, xIdx)) %></label>
                                <input type="hidden" id="idNumber_<% cwStr(xlngOutputRowCount) %>" value="<% cwStr(apWorkNebikiKubun.RecordTbl(P_CON_IDX_HIKIWK_KUBUN_RENKEI_NEBIKIKUBUNCD, xIdx)) %>" />
                            <% End If %>
                            <input type="hidden" id="idEditable_<% cwStr(xlngOutputRowCount) %>" value="<% cwStr(xlngEditable) %>" />
                        </td>
                        <td class="cell_field">
                            <input type="text" id="idName_<% cwStr(xlngOutputRowCount) %>" class="txt_100per" maxlength="20" value="<% cwStr(apWorkNebikiKubun.RecordTbl(P_CON_IDX_HIKIWK_KUBUN_RENKEI_NAME, xIdx)) %>" <% cwStr(xstrDisabled) %> />
                        </td>
                        <td class="cell_field cell_center">
                            <%
                            For xIdxRadio = P_CON_NEBIKI_KUBUN_MIN to P_CON_NEBIKI_KUBUN_MAX
                            %>
                                <label for="idKubun<% cwStr(xIdxRadio) %>_<% cwStr(xlngOutputRowCount) %>" id="idKubunLabel<% cwStr(xIdxRadio) %>_<% cwStr(xlngOutputRowCount) %>">
                                    <input type="radio" name="idKubun_<% cwStr(xlngOutputRowCount) %>" id="idKubun<% cwStr(xIdxRadio) %>_<% cwStr(xlngOutputRowCount) %>" <% cwStr(cfCompareToChecked(cStr(xIdxRadio), xstrNebikiKubun)) %> value="<% cwStr(xIdxRadio) %>" <% cwStr(xstrDisabled) %> />
                                    <% cwStr(aparrNebikiKubunName(xIdxRadio)) %>
                                </label>
                            <%
                            Next
                            %>
                        </td>
                        <%
                        If xlngTicketUse = 1 Then
                        %>
                        <td class="cell_field cell_center">
                            <select id="idTicket_<% cwStr(xlngOutputRowCount) %>" <% cwStr(xstrDisabled) %> >
                                <option value="0">選択なし</option>
                                <%
                                    For xIdxTicket = 0 To apUsableTicket.RecordCnt - 1
                                %>
                                        <option value="<% cwStr(apUsableTicket.RecordTbl(P_CON_IDX_TICKET_TICKETCD, xIdxTicket)) %>" <% cwStr(cfCompareToSelected(apWorkNebikiKubun.RecordTbl(P_CON_IDX_HIKIWK_KUBUN_RENKEI_TICKETCD, xIdx), apUsableTicket.RecordTbl(P_CON_IDX_TICKET_TICKETCD, xIdxTicket))) %>>
                                            <% cwStr(apUsableTicket.RecordTbl(P_CON_IDX_TICKET_NAME, xIdxTicket)) %>
                                        </option>
                                <%
                                    Next
                                %>
                            </select>
                        </td>
                        <%
                        End If

                        '「99」の場合は空白設定
                        Dim xstrSetPriorityValue
                        xstrSetPriorityValue = apWorkNebikiKubun.RecordTbl(P_CON_IDX_HIKIWK_KUBUN_RENKEI_PRIORITY, xIdx)
                        If xstrSetPriorityValue = "99" Then
                            xstrSetPriorityValue = ""
                        End If
                        %>
                        <td class="cell_field cell_center">
                            <input type="text" id="idPriority_<% cwStr(xlngOutputRowCount) %>" class="txtNum4 txt_right" maxlength="2" value="<% cwStr(xstrSetPriorityValue) %>" <% cwStr(xstrDisabled) %> />
                        </td>
                        <%
                        If xlngRenkeiUse = 2 Then
                        %>
                        <td class="cell_field">
                            <input type="text" id="idGaibu_<% cwStr(xlngOutputRowCount) %>" class="txt_100per" maxlength="20" value="<% cwStr(apWorkNebikiKubun.RecordTbl(P_CON_IDX_HIKIWK_KUBUN_RENKEI_GAIBUCD, xIdx)) %>" <% cwStr(xstrDisabled) %> />
                        </td>
                        <%
                        End If
                        %>
                    </tr>
                    <%
                        '出力行数＋１
                        xlngOutputRowCount = xlngOutputRowCount + 1
                    End If
                    %>
                <%
                    '出力値引区分保持
                    xstrNebikiKubunCdPre = xstrNebikiKubunCd
                Next
                %>
            </tbody>
            </table>
            <br />
            <div style="float:left">
                <% cwStr(xstrScopeOfNumber) %>
                <% If aplngTenpoCd = 0 Then %>
                <br />
                    <span style="margin-bottom:10px;text-align:center"><% cwStr(P_CON_KUBUN_GAMEN_MESSAGE_ZENTEN) %></span>
                <% End If %>
            </div>
            <div class="clearfix" style="width:800px;text-align:right;">
                <img src="<% cwStr(G_CON_IMG_BTN_SUB_ADD_ROW) %>" name="imgBtnAddLineNebiki" class="img_button" onclick="afAddRowNebiki()">
            </div>

            <% '行追加用のベース記載' %>
	        <table class="nodisp">
	        <tbody id="tbodyBase_InsertRecord">
                <tr>
                    <td class="cell_field cell_center">
                        <input type="text" class="idNumber txtNum4" maxlength="2" value="" />
                        <input type="hidden" class="idEditable" value="<% cwStr(P_CON_EDITABLE_OK) %>" />
                    </td>
                    <td class="cell_field">
                        <input type="text" class="idName txt_100per" maxlength="20" value="" />
                    </td>
                    <td class="cell_field cell_center">
                        <%
                        For xIdxRadio = P_CON_NEBIKI_KUBUN_MIN to P_CON_NEBIKI_KUBUN_MAX
                        %>
                            <label for="idKubun<% cwStr(xIdxRadio) %>" class="idKubunLabel<% cwStr(xIdxRadio) %>">
                                <input type="radio" name="idKubun" class="idKubun<% cwStr(xIdxRadio) %>" value="<% cwStr(xIdxRadio) %>" <% cwStr(cfCompareToChecked(cStr(xIdxRadio), "1")) %> />
                                <% cwStr(aparrNebikiKubunName(xIdxRadio)) %>
                            </label>
                        <%
                        Next
                        %>
                    </td>
                    <%
                    If xlngTicketUse = 1 Then
                    %>
                    <td class="cell_field cell_center">
                        <select class="idTicket" >
                            <option value="0">選択なし</option>
                            <%
                                For xIdxTicket = 0 To apUsableTicket.RecordCnt - 1
                            %>
                                    <option value="<% cwStr(apUsableTicket.RecordTbl(P_CON_IDX_TICKET_TICKETCD, xIdxTicket)) %>">
                                        <% cwStr(apUsableTicket.RecordTbl(P_CON_IDX_TICKET_NAME, xIdxTicket)) %>
                                    </option>
                            <%
                                Next
                            %>
                        </select>
                    </td>
                    <%
                    End If
                    %>
                    <td class="cell_field cell_center">
                        <input type="text" class="idPriority txtNum4 txt_right" maxlength="2" value="" />
                    </td>
                    <%
                    If xlngRenkeiUse = 2 Then
                    %>
                    <td class="cell_field">
                        <input type="text" class="idGaibu txt_100per" maxlength="20" value="" />
                    </td>
                    <%
                    End If
                    %>
                </tr>
	        </tbody>
            </table>

            <% '「値引区分」に関する処理用値の渡し' %>
            <input type="hidden" id="idNebikiRowCount" value="<% cwStr(xlngOutputRowCount) %>" />
            <input type="hidden" id="idNebikiKagen"    value="<% cwStr(xlngKagen) %>" />
            <input type="hidden" id="idNebikiJyogen"   value="<% cwStr(xlngJyogen) %>" />
            <input type="hidden" id="idTicketUse"      value="<% cwStr(xlngTicketUse) %>" />
            <input type="hidden" id="idGaibuRenkei"    value="<% cwStr(xlngRenkeiUse) %>" />

        </div>    
<%
End Sub

Sub asCreateHtml_TaxType()
'************************************************************************
'*  関数名      : asCreateHtml_TaxType()
'*  機能概要    : 税種類設定画面出力（画面番号９）
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xstrTaxTypeSetFlag
    Dim xdateNewTaxTypeStartDay
    Dim xIdx
    
    xstrTaxTypeSetFlag = apWorkTaxType.RecordTbl(P_CON_IDX_WK_TAX_TYPE_SET_FLAG, 0)
    xdateNewTaxTypeStartDay = apWorkTaxType.RecordTbl(P_CON_IDX_WK_TAX_TYPE_NEW_TAX_TYPE_START_DATE, 0)
%>
        <div style="width:100%;">
            <label id="idlblTaxType_<% cwStr(P_CON_TAX_TYPE_NOT_SET) %>" for="idrdoTaxType_<% cwStr(P_CON_TAX_TYPE_NOT_SET) %>">
                <input type="radio" name="nameTaxType" id="idrdoTaxType_<% cwStr(P_CON_TAX_TYPE_NOT_SET) %>" value="<% cwStr(P_CON_TAX_TYPE_NOT_SET) %>" <% cwStr(cfCompareToChecked(xstrTaxTypeSetFlag, P_CON_TAX_TYPE_NOT_SET)) %> />
                メーカーの推奨設定を使用する
            </label>
            <label id="idlblTaxType_<% cwStr(P_CON_TAX_TYPE_SET) %>" for="idrdoTaxType_<% cwStr(P_CON_TAX_TYPE_SET) %>">
                <input type="radio" name="nameTaxType" id="idrdoTaxType_<% cwStr(P_CON_TAX_TYPE_SET) %>" value="<% cwStr(P_CON_TAX_TYPE_SET) %>" <% cwStr(cfCompareToChecked(xstrTaxTypeSetFlag, P_CON_TAX_TYPE_SET)) %> />
                税種類を設定する
            </label>
            <table class="tbl_radius tbl_border">
            <tbody id="tbodyTaxType">
                <tr>
                    <td class="cell_header" style="text-align:center;" rowspan="2">
                        設定キー
                    </td>
                    <td class="cell_header" style="text-align:center;" rowspan="2">
                        設定名
                    </td>
                    <td class="cell_header" style="text-align:center;" rowspan="2">
                        消費税区分
                    </td>
                    <td class="cell_header" style="text-align:center;" rowspan="2">
                        消費税率区分
                    </td>
                    <td class="cell_header" style="text-align:center;" colspan="2">
                        <input type="text" name="txtNewTaxTypeStartDay_Y" id="dateNewTaxTypeStartDay_Y" maxlength="4" class="txtNum4" onchange="afGetYoubi();" value="<%=cfYear(xdateNewTaxTypeStartDay)%>">
                        年
                        <select id="dateNewTaxTypeStartDay_M" aspitdate="true">
                            <% Call csMakeNumberList(1, 12, 2, cfMonth(xdateNewTaxTypeStartDay), "") %>
                        </select>
                        月
                        <select id="dateNewTaxTypeStartDay_D" aspitdate="true">
                            <% Call csMakeNumberList(1, 31, 2, cfDay(xdateNewTaxTypeStartDay), "") %>
                        </select>
                        日
                        <span id="dateNewTaxTypeStartDay_W"></span>
                        <img name="imgNewTaxTypeStartDay_Calender" id="dateNewTaxTypeStartDay_Cal" src="<% cwStr(G_CON_IMG_CALENDER) %>" class="point imgCalender img_button" alt="カレンダー" title="カレンダーを表示します"/>
                        <input type="hidden" id="idNewTaxTypeStartDay" value="<% cwStr(xdateNewTaxTypeStartDay) %>" />
                        以降
                    </td>
                </tr>
                <tr>
                    <td class="cell_header" style="text-align:center;">
                        新消費税区分
                    </td>
                    <td class="cell_header" style="text-align:center;">
                        新消費税率区分
                    </td>
                </tr>
                <%
                For xIdx = 0 To apWorkTaxType.RecordCnt - 1
                %>
                    <tr>
                        <td class="cell_field cell_center">
                            <% cwStr(apWorkTaxType.RecordTbl(P_CON_IDX_WK_TAX_TYPE_TAX_TYPE_CD, xIdx)) %>
                            <input type="hidden" id="idTaxTypeCd_<% cwStr(xIdx) %>" value="<% cwStr(apWorkTaxType.RecordTbl(P_CON_IDX_WK_TAX_TYPE_TAX_TYPE_CD, xIdx)) %>" />
                        </td>
                        <td class="cell_field cell_center">
                            <% cwStr(apWorkTaxType.RecordTbl(P_CON_IDX_WK_TAX_TYPE_TAX_TYPE_NAME, xIdx)) %>
                            <input type="hidden" id="idTaxTypeName_<% cwStr(xIdx) %>" value="<% cwStr(apWorkTaxType.RecordTbl(P_CON_IDX_WK_TAX_TYPE_TAX_TYPE_NAME, xIdx)) %>" />
                        </td>
                        <td class="cell_field cell_center">
                            <label id="idlblTaxKubun_<% cwStr(P_CON_TAX_KUBUN_UCHIZEI & "_" & xIdx) %>" for="idrdoTaxKubun_<% cwStr(P_CON_TAX_KUBUN_UCHIZEI & "_" & xIdx) %>">
                                <input type="radio" name="nameTaxKubun_<% cwStr(xIdx) %>" id='idrdoTaxKubun_<% cwStr(P_CON_TAX_KUBUN_UCHIZEI & "_" & xIdx) %>' value="<% cwStr(P_CON_TAX_KUBUN_UCHIZEI) %>" <% cwStr(cfCompareToChecked(apWorkTaxType.RecordTbl(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN, xIdx), P_CON_TAX_KUBUN_UCHIZEI)) %> />
                                内税
                            </label>
                            <label id='idlblTaxKubun_<% cwStr(P_CON_TAX_KUBUN_SOTOZEI & "_" & xIdx) %>' for="idrdoTaxKubun_<% cwStr(P_CON_TAX_KUBUN_SOTOZEI & "_" & xIdx) %>">
                                <input type="radio" name="nameTaxKubun_<% cwStr(xIdx) %>" id='idrdoTaxKubun_<% cwStr(P_CON_TAX_KUBUN_SOTOZEI & "_" & xIdx) %>' value="<% cwStr(P_CON_TAX_KUBUN_SOTOZEI) %>" <% cwStr(cfCompareToChecked(apWorkTaxType.RecordTbl(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN, xIdx), P_CON_TAX_KUBUN_SOTOZEI)) %> />
                                外税
                            </label>
                            <label id="idlblTaxKubun_<% cwStr(P_CON_TAX_KUBUN_HIKAZEI & "_" & xIdx) %>" for="idrdoTaxKubun_<% cwStr(P_CON_TAX_KUBUN_HIKAZEI & "_" & xIdx) %>">
                                <input type="radio" name="nameTaxKubun_<% cwStr(xIdx) %>" id='idrdoTaxKubun_<% cwStr(P_CON_TAX_KUBUN_HIKAZEI & "_" & xIdx) %>' value="<% cwStr(P_CON_TAX_KUBUN_HIKAZEI) %>" <% cwStr(cfCompareToChecked(apWorkTaxType.RecordTbl(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN, xIdx), P_CON_TAX_KUBUN_HIKAZEI)) %> />
                                非課税
                            </label>
                        </td>
                        <td class="cell_field cell_center">
                            <label id='idlblTaxRateKubun_<% cwStr(P_CON_TAX_RATE_KUBUN_STANDARD & "_" & xIdx) %>' for="idrdoTaxRateKubun_<% cwStr(P_CON_TAX_RATE_KUBUN_STANDARD & "_" & xIdx) %>">
                                <input type="radio" name="nameTaxRateKubun_<% cwStr(xIdx) %>" id='idrdoTaxRateKubun_<% cwStr(P_CON_TAX_RATE_KUBUN_STANDARD & "_" & xIdx) %>' value="<% cwStr(P_CON_TAX_RATE_KUBUN_STANDARD) %>" <% cwStr(cfCompareToChecked(apWorkTaxType.RecordTbl(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN, xIdx), P_CON_TAX_RATE_KUBUN_STANDARD)) %> />
                                標準税率
                            </label>
                            <label id="idlblTaxRateKubun_<% cwStr(P_CON_TAX_RATE_KUBUN_REDUCED & "_" & xIdx) %>" for="idrdoTaxRateKubun_<% cwStr(P_CON_TAX_RATE_KUBUN_REDUCED & "_" & xIdx) %>">
                                <input type="radio" name="nameTaxRateKubun_<% cwStr(xIdx) %>" id='idrdoTaxRateKubun_<% cwStr(P_CON_TAX_RATE_KUBUN_REDUCED & "_" & xIdx) %>' value="<% cwStr(P_CON_TAX_RATE_KUBUN_REDUCED) %>" <% cwStr(cfCompareToChecked(apWorkTaxType.RecordTbl(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN, xIdx), P_CON_TAX_RATE_KUBUN_REDUCED)) %> />
                                軽減税率
                            </label>
                        </td>
                        <td class="cell_field cell_center new_tax_type">
                            <label id="idlblTaxKubunNew_<% cwStr(P_CON_TAX_KUBUN_UCHIZEI & "_" & xIdx) %>" for="idrdoTaxKubunNew_<% cwStr(P_CON_TAX_KUBUN_UCHIZEI & "_" & xIdx) %>">
                                <input type="radio" name="nameTaxKubunNew_<% cwStr(xIdx) %>" id='idrdoTaxKubunNew_<% cwStr(P_CON_TAX_KUBUN_UCHIZEI & "_" & xIdx) %>' value="<% cwStr(P_CON_TAX_KUBUN_UCHIZEI) %>" <% cwStr(cfCompareToChecked(apWorkTaxType.RecordTbl(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN_NEW, xIdx), P_CON_TAX_KUBUN_UCHIZEI)) %> />
                                内税
                            </label>
                            <label id='idlblTaxKubunNew_<% cwStr(P_CON_TAX_KUBUN_SOTOZEI & "_" & xIdx) %>' for="idrdoTaxKubunNew_<% cwStr(P_CON_TAX_KUBUN_SOTOZEI & "_" & xIdx) %>">
                                <input type="radio" name="nameTaxKubunNew_<% cwStr(xIdx) %>" id='idrdoTaxKubunNew_<% cwStr(P_CON_TAX_KUBUN_SOTOZEI & "_" & xIdx) %>' value="<% cwStr(P_CON_TAX_KUBUN_SOTOZEI) %>" <% cwStr(cfCompareToChecked(apWorkTaxType.RecordTbl(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN_NEW, xIdx), P_CON_TAX_KUBUN_SOTOZEI)) %> />
                                外税
                            </label>
                            <label id="idlblTaxKubunNew_<% cwStr(P_CON_TAX_KUBUN_HIKAZEI & "_" & xIdx) %>" for="idrdoTaxKubunNew_<% cwStr(P_CON_TAX_KUBUN_HIKAZEI & "_" & xIdx) %>">
                                <input type="radio" name="nameTaxKubunNew_<% cwStr(xIdx) %>" id='idrdoTaxKubunNew_<% cwStr(P_CON_TAX_KUBUN_HIKAZEI & "_" & xIdx) %>' value="<% cwStr(P_CON_TAX_KUBUN_HIKAZEI) %>" <% cwStr(cfCompareToChecked(apWorkTaxType.RecordTbl(P_CON_IDX_WK_TAX_TYPE_TAX_KUBUN_NEW, xIdx), P_CON_TAX_KUBUN_HIKAZEI)) %> />
                                非課税
                            </label>
                        </td>
                        <td class="cell_field cell_center new_tax_type">
                            <label id='idlblTaxRateKubunNew_<% cwStr(P_CON_TAX_RATE_KUBUN_STANDARD & "_" & xIdx) %>' for="idrdoTaxRateKubunNew_<% cwStr(P_CON_TAX_RATE_KUBUN_STANDARD & "_" & xIdx) %>">
                                <input type="radio" name="nameTaxRateKubunNew_<% cwStr(xIdx) %>" id='idrdoTaxRateKubunNew_<% cwStr(P_CON_TAX_RATE_KUBUN_STANDARD & "_" & xIdx) %>' value="<% cwStr(P_CON_TAX_RATE_KUBUN_STANDARD) %>" <% cwStr(cfCompareToChecked(apWorkTaxType.RecordTbl(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN_NEW, xIdx), P_CON_TAX_RATE_KUBUN_STANDARD)) %> />
                                標準税率
                            </label>
                            <label id="idlblTaxRateKubunNew_<% cwStr(P_CON_TAX_RATE_KUBUN_REDUCED & "_" & xIdx) %>" for="idrdoTaxRateKubunNew_<% cwStr(P_CON_TAX_RATE_KUBUN_REDUCED & "_" & xIdx) %>">
                                <input type="radio" name="nameTaxRateKubunNew_<% cwStr(xIdx) %>" id='idrdoTaxRateKubunNew_<% cwStr(P_CON_TAX_RATE_KUBUN_REDUCED & "_" & xIdx) %>' value="<% cwStr(P_CON_TAX_RATE_KUBUN_REDUCED) %>" <% cwStr(cfCompareToChecked(apWorkTaxType.RecordTbl(P_CON_IDX_WK_TAX_TYPE_TAX_RATE_KUBUN_NEW, xIdx), P_CON_TAX_RATE_KUBUN_REDUCED)) %> />
                                軽減税率
                            </label>
                        </td>
                    </tr>
                <%
                Next
                %>
            </tbody>
            </table>
            <input type="hidden" id="idTaxTypeRowCount" value="<% cwStr(apWorkTaxType.RecordCnt) %>" />
        </div>    
<%
End Sub

Sub asCreateHtml_MeisaiSearch_Success()
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch_Success()
'*  機能概要    : 正常時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'*              : Rev 17.3.15  16_083 TECPOS客層別売上集信対応 by 八太
'*              : Rev 19.8.22  No.18_015 軽減税率対応(s-57) - ⑥売上管理 by 吉村み
'************************************************************************
    Dim xlngSearchResult
    Dim xlngKengenConfirm
    xlngKengenConfirm = 0
    'CommitMode=1でマスタ更新確定モード（0はワークのみ更新）
    If aplngCommitMode <> P_CON_COMMIT_MODE_NORMAL Then
        xlngSearchResult = P_CON_RESULT_CODE_FINISH     '11
        If Not IsEmpty(apSelectedKeiro) And apSelectedKeiro.RecordCnt <> 0 Then
            If cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIRO_PUTGET, 0)) = P_CON_PUTGETTYPE_PUT And _
               cLng(apSelectedKeiro.RecordTbl(P_CON_IDX_KEIROSOKAN_EACH_KENGEN, 0)) = 1 Then
                xlngKengenConfirm = 1
            End If
        End If
    Else
        xlngSearchResult = G_CON_RESULT_CODE_SUCCESSFUL '0
    End If
    Call csOutputLogDebug("asCreateHtml_MeisaiSearch_Success(tourokuLoad_meisai.asp)", "成功時の共通部書込み", agblnDebugMode)
%>
    <input type="hidden" id="idMyGamenNo"            value="<% cwStr(aplngNextGamenNo) %>" />           <%'表示している画面の画面番号（1～） %>
    <input type="hidden" id="idTotalGamenCount"      value="<% cwStr(aplngGamenUseFullCount) %>" />     <%'POS種別に対応した、使用画面の数（ajax側で設定）」 %>
    <input type="hidden" id="idGamenCountFromFirst"  value="<% cwStr(aplngGamenCountFromFirst) %>" />   <%'表示している画面が「何番目」か（1～）%>
    <input type="hidden" id="idCopyWithMode"         value="<% cwStr(aplngCopyWithMode) %>" />          <%'コピー新規状態 %>
    <input type="hidden" id="idUpdateButtonFlag"     value="<% cwStr(aplngUpdateButtonFlag) %>" />      <%'更新ボタン表示ONOFF（1：ON、0：OFF）%>
    <input type="hidden" id="idFollowZenten"         value="<% cwStr(aplngFollowZenten) %>" />          <%'全店設定準拠有無 %>

    <input type="hidden" id="idTargetKigyoCd"         value="<% cwStr(aplngKigyoCd) %>" />          <%'企業CD %>
    <input type="hidden" id="idTargetTenpoCd"         value="<% cwStr(aplngTenpoCd) %>" />          <%'店舗CD %>
    <input type="hidden" id="idTargetPosType"         value="<% cwStr(aplngPosType) %>" />          <%'POS種別 %>
    <input type="hidden" id="idWorkCreateDate"        value="<% cwStr(apstrWorkCreateDate) %>" />   <%'作成日時 %>
    <input type="hidden" id="idSelectedKeiro"         value="<% cwStr(aplngKeiroCd) %>" />          <%'選択経路 %>
    <input type="hidden" id="idInitialPosType"        value="<% cwStr(aplngPosType_Old) %>" />      <%'変更前POS種別 %>
    <input type="hidden" id="idInitialKeiroCd"        value="<% cwStr(aplngKeiroCd_Old) %>" />      <%'変更前経路CD %>

    <input type="hidden" id="idNewOrUpdMode"          value="<% cwStr(aplngNewOrUpdMode) %>" />          <%'新規／更新モード %>
    <input type="hidden" id="idJissekiDispCount"      value="<% cwStr(aplngJissekiDispCount) %>" />      <%'売上実績取込設定画面表示回数 %>
    <input type="hidden" id="idUriageDispCount"       value="<% cwStr(aplngUriageDispCount) %>" />       <%'売上区分設定画面表示回数 %>
    <input type="hidden" id="idNebikiDispCount"       value="<% cwStr(aplngNebikiDispCount) %>" />       <%'値引区分設定画面表示回数 %>

    <input type="hidden" id="idKengenConfirm"         value="<% cwStr(xlngKengenConfirm) %>" />          <%'権限確認有無 %>
    <input type="hidden" id="idKengenTargetPath"      value="<% cwStr(apstrMkdirPath) %>" />            <%'MKDIRを行った対象のパス（実際作ったときのみ設定） %>
    <input type="hidden" id="idFollowZentenOrNot"     value="<% cwStr(aplngFollowZentenOrNot) %>" />      <%'全店準拠の店舗をカウント（全店設定時のみセット） %>

    <input type="hidden" id="idZentenNextButton"     value="<% cwStr(aplngZentenNextButton) %>" />      <%'全店準拠の次へボタン表示ONOFF %>
    <input type="hidden" id="idZentenCommitButton"   value="<% cwStr(aplngZentenCommitButton) %>" />      <%'全店準拠の更新ボタン表示ONOFF %>

    <input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(xlngSearchResult) %>" />

    <input type="hidden" id="hidSotsuResult"        value="<% cwStr(aplngSotsuResultCd) %>" />
    <input type="hidden" id="hidCommitMode"         value="<% cwStr(aplngCommitMode) %>" />

<%  
      
End Sub

Sub asCreateHtml_MeisaiSearch_Error()
'************************************************************************
'*  関数名      : asCreateHtml_MeisaiSearch_Error()
'*  機能概要    : エラー時の検索処理結果HTMLを出力する
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 15.10.21 新規作成 by 八太
'************************************************************************
    
    Response.Clear()
    Response.ContentType = "text/html"
    Response.Charset = "Shift_JIS"
%>
<input type="hidden" id="hidMeisaiSearchResult" value="<% cwStr(aplngResultCode) %>" />
<%  
End Sub
%>
