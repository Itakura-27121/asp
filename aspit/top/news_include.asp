<!-- news_include.asp -->
<%
'************************************************************************
'*  ファイル名  : news_include.asp
'*  機能概要    : メイン画面を表示するasp
'*  備考        : フレームありの場合、『トップ画面のフレーム右下』に表示
'*              : 
'*  更新履歴    : Rev 12.2.16  新規作成(news.aspから移植) by 鈴木
'*              : Rev 12.9.26  勤怠・応援エラー件数表示対応 by 酒匂
'*              : Rev 13.2.25  レスポンス改善 by 神田
'*              : Rev 14.4.22  リンク先変更 by 樋野
'*              : Rev 14.7.17  仕入先ログイン時リンク修正 by 福岡
'*              : Rev 14.7.23  未処理データ表示処理修正(g系/t系対応) by 土井
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'*              : Rev 18.10.1  「掲示板」「社内情報交換」一覧を非表示に変更 by ISP河野
'************************************************************************
CONST P_CON_NEWS_FieldColor="#FFFFA4"
CONST P_CON_NEWS_TitleColor="orange"
'掲示板、イントラへ遷移する際のクエリ文字列を制限するために
'次へ、前へで移動できる件数を制限(IE6のURL文字数制限に対応)
CONST P_CON_MAX_SHIFT_COUNT = 100

Dim apstrNews_ReturnUrl

Dim aparrNews_Title()
Dim apstrNews_PopupOsirase
Dim apstrNews_OnloadEvent
Dim apstrNews_SysDate

Dim apintNews_OsiraseDisplayCount
Dim apintNews_BBSDisplayCount
Dim apintNews_IntraDisplayCount

Dim apintNews_NewDisplaySpan
Dim aparrNews_OsiraseData()
Dim apintNews_OsiraseCnt

Dim aparrNews_BBSSendData()
Dim apintNews_BBSSendCnt
Dim apsreNews_BBSSendAllCd

Dim apstrNews_BBSReceive1Title
Dim aparrNews_BBSReceive1Data()
Dim apintNews_BBSReceive1Cnt
Dim apstrNews_BBSReceive1AllCd

Dim apstrNews_BBSReceive2Title
Dim aparrNews_BBSReceive2Data()
Dim apintNews_BBSReceive2Cnt
Dim apstrNews_BBSReceive2AllCd

Dim aparrNews_IntraData()
Dim apintNews_IntraCnt
Dim apstrNews_IntraAllCd

Dim apintNews_IntMikaitoCnt
Dim apintNews_IntMachiCnt
Dim apstrNews_PgId()            'ﾌﾟﾛｸﾞﾗﾑID
Dim apstrNews_MenuData()        'ﾒﾆｭｰﾃﾞｰﾀ
Dim aparrNews_MishoriData()     '未処理ﾃﾞｰﾀ
Const P_CON_NEWS_PGID   = 0     'ﾌﾟﾛｸﾞﾗﾑID
Const P_CON_NEWS_TITLE  = 1     '表示ﾀｲﾄﾙ
Const P_CON_NEWS_MENUID = 2     'ﾒﾆｭｰID
Const P_CON_NEWS_LINK   = 3     'LinkURL
Const P_CON_NEWS_TABLET = 4     'ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰID
Const P_CON_NEWS_DATE   = 5     '処理日時
Const P_CON_NEWS_COUNT  = 6     '店舗件数
Const P_CON_NEWS_ALLCNT = 7     '全企業件数

Dim apintNews_MishoriFlg        '未処理表示ﾌﾗｸﾞ(0:表示対象外, 1:ﾃﾞｰﾀのみ表示対象外, 2:全表示)
Dim apstrNews_KinkyuFlg         '緊急連絡先ﾒｯｾｰｼﾞ表示ﾌﾗｸﾞ
Dim apintNews_WaitTime          'お知らせﾎﾟｯﾌﾟｱｯﾌﾟ表示待ち時間
Dim apintNews_KintaiErrorFlg    '勤怠・応援エラー表示ﾌﾗｸﾞ(0:表示対象外, 1:表示)
Dim apintIkoCompFlg             '新受発注移行完了フラグ(0:未移行 1:移行済)


Dim aparrNews_KintaiErrorData() '勤怠・応援エラーﾃﾞｰﾀ

Dim apstrNews_FrameFlag         'フレームありフラグ
    apstrNews_FrameFlag = ""


Sub asNews_Main()
'************************************************************************
'*  関数名      : Sub asNews_Main()
'*  機能概要    : メイン
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'*              : Rev 17.11.27 No.17_034 PHPログオン対応 by 吉村
'************************************************************************
    
    '*** 未処理画面に遷移時
    '     各項目をSessionにｾｯﾄ ***
    If Request("hidMenuId") <> "" Then
        Session("MenuId")         = Request("hidMenuId")
        Call csUpdateSessionMenuId()
        '-----------------------------------------------
        ' セッションのワーク値セット
        '-----------------------------------------------
        Dim xBackup_WK_ComType
        Dim xBackup_WK_ComCD
        Dim xBackup_WK_ComName
        Dim xBackup_WK_BrcCD
        Dim xBackup_WK_BrcName
        xBackup_WK_ComType  = Trim(cfTryCStr(Session("WK_ComType")))
        xBackup_WK_ComCD    = Trim(cfTryCStr(Session("WK_ComCD")))
        xBackup_WK_ComName  = Trim(cfTryCStr(Session("WK_ComName")))
        xBackup_WK_BrcCD    = Trim(cfTryCStr(Session("WK_BrcCD")))
        xBackup_WK_BrcName  = Trim(cfTryCStr(Session("WK_BrcName")))
        Session("WK_ComType")     = Session("ComType")
        Session("WK_ComCD")       = Session("ComCD")
        Session("WK_ComName")     = Session("ComName")
        Session("WK_BrcCD")       = Session("BrcCD")
        If IsNull(Session("BrcName")) Then
            Session("WK_BrcName") = ""
        Else
            Session("WK_BrcName") = Session("BrcName")
        End If
        'ログオン情報テーブルのセッション値を更新
        If xBackup_WK_ComType  <> Trim(cfTryCStr(Session("WK_ComType"))) Or _
            xBackup_WK_ComCD   <> Trim(cfTryCStr(Session("WK_ComCD"))) Or _
            xBackup_WK_ComName <> Trim(cfTryCStr(Session("WK_ComName"))) Or _
            xBackup_WK_BrcCD   <> Trim(cfTryCStr(Session("WK_BrcCD"))) Or _
            xBackup_WK_BrcName <> Trim(cfTryCStr(Session("WK_BrcName"))) Then
            If Not cfUpdateSessionValues(Nothing) Then
                Response.Redirect (LOAD_MAPPATH & "/food/common/errorselect.asp?errorCd=0")
                Exit Sub
            End If
        End If
        
    End If
    
    '緊急連絡先登録ﾒｯｾｰｼﾞ表示ﾌﾗｸﾞ設定(初期値=非表示(0))
    apstrNews_KinkyuFlg = "0"
    
    'お知らせﾎﾟｯﾌﾟｱｯﾌﾟ表示待ち時間
    If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
        apintNews_WaitTime = 1000
    Else
        apintNews_WaitTime = 0
    End If
    
    apstrNews_SysDate = Left(cfSetDatetime(),10)
    
    '個別ﾒﾆｭｰ使用判定
    If Not afCheckKobetsuMenu(apstrNews_ReturnUrl) Then
        Exit Sub
    End If
    
    'ポータルコントロールマスタ取得
    If Not afNews_GetPortalControl() Then
        Exit Sub
    End If
    
    'マイメニューボタン表示判定（ﾕｰｻﾞの判定）
    If apstrNews_ReturnUrl = "" Then '個別ﾒﾆｭｰでないときのみ
        If Not afCheckUsingMyMenu() Then
            Exit Sub
        End If
    End If
    
    'ﾒﾆｭｰ管理ﾃﾞｰﾀの取得
    If Not afNews_GetMenuTitle() Then
        Exit Sub
    End If
    
    '緊急連絡先表示ﾒｯｾｰｼﾞﾌﾗｸﾞ判定
    If Not afNews_SetKinkyuMsgFlg() Then
        Call asTopErrorHTML(99)
        Exit Sub
    End If
    
    'ポップアップ表示するASPITからのお知らせを取得
    If Not afNews_GetOsirase(1) Then
        Call asTopErrorHTML(99)
        Exit Sub
    End If
    
    'ASPITからのお知らせを取得
    If Not afNews_GetOsirase(0) Then
        Call asTopErrorHTML(99)
        Exit Sub
    End If
    
    
    'ASPIT管理者、スーパーバイザーログイン時は掲示板を使用しない
    If (Trim(CStr(SESSION("ComType"))) <> CON_ASPIT) And (Trim(CStr(SESSION("ComType"))) <> CON_SV) Then
        '未回答件数、回答待ち件数取得
        If Not afNews_GetCountByStatus() Then
            Call asTopErrorHTML(99)
            Exit Sub
        End If
        
        '自投稿分掲示板を取得
        If Not afNews_GetBBSSend() Then
            Call asTopErrorHTML(99)
            Exit Sub
        End If
        
        '取引先との関連があるかをチェック①
        If Not afNews_CheckBBSReceive(1) Then
            Call asTopErrorHTML(99)
            Exit Sub
        End If
        
        '受信分の掲示板を取得①
        If apstrNews_BBSReceive1Title <> "" Then
            If Not afNews_GetBBSReceive(1) Then
                Call asTopErrorHTML(99)
                Exit Sub
            End If
        End If
        
        Select Case Trim(Session("ComType"))
        Case CON_SIIRE,CON_HONBU,CON_SV '仕入先,企業（本部）
            '取引先との関連があるかをチェック②
            If Not afNews_CheckBBSReceive(2) Then
                Call asTopErrorHTML(99)
                Exit Sub
            End If
            
            '受信分の掲示板を取得②
            If apstrNews_BBSReceive2Title <> "" Then
                If Not afNews_GetBBSReceive(2) Then
                    Call asTopErrorHTML(99)
                    Exit Sub
                End If
            End If
            
        End Select
        
        '社内情報交換データを取得
        If Trim(Session("ComType"))<> CON_MAKERKBN Then
            If Not afNews_GetIntra(Trim(Session("ComType"))) Then
                Call asTopErrorHTML(99)
                Exit Sub
            End If
        End If
        
    End If

    '掲示板ボタン表示判定
    If Not afCheckUsingBBS() Then
        Call asTopErrorHTML(99)
        Exit Sub
    End If

    '社内情報交換ボタン表示判定
    If Trim(Session("ComType"))<> CON_MAKERKBN Then
        apUsingIntra = true
    Else
        apUsingIntra = false
    End If

    'M_発注ｺﾝﾄﾛｰﾙを参照し新受発注に移行しているか判定
    If Not afCheckNewOrder() Then
        Exit Sub
    End If

    'ﾌﾟﾛｸﾞﾗﾑIDのｾｯﾄ
    Select Case Trim(Session("ComType"))
    Case CON_SIIRE
        '仕入ﾛｸﾞｲﾝ
        Redim apstrNews_PgId(0,2)
        apstrNews_PgId(0,0) = "jf04"
        apstrNews_PgId(0,1) = "売上伝票未出荷件数"
        apstrNews_PgId(0,2) = "gjf04"
    Case CON_HONBU
        '企業本部ﾛｸﾞｲﾝ
        Redim apstrNews_PgId(1,2)
        If apintIkoCompFlg = 0 Then
            '新受発注未移行企業
            apstrNews_PgId(0,0) = "sf03"
            apstrNews_PgId(0,1) = "仕入伝票未検品件数"
            apstrNews_PgId(0,2) = "gsf03"
            
            apstrNews_PgId(1,0) = "mf42"
            apstrNews_PgId(1,1) = "食材未承認件数"
            apstrNews_PgId(1,2) = "gmf42"
        Else
            '新受発注移行済企業 
            apstrNews_PgId(0,0) = "sf03"
            apstrNews_PgId(0,1) = "仕入伝票未検品件数"
            apstrNews_PgId(0,2) = "gsf03"
            
            apstrNews_PgId(1,0) = "mf42"
            apstrNews_PgId(1,1) = "食材未承認件数"
            apstrNews_PgId(1,2) = "gmf42"
        End If
    Case CON_TENPO
        '企業店舗ﾛｸﾞｲﾝ
        Redim apstrNews_PgId(0,2)
        If apintIkoCompFlg = 0 Then
            '新受発注未移行企業
            apstrNews_PgId(0,0) = "sf03"
            apstrNews_PgId(0,1) = "仕入伝票未検品件数"
            apstrNews_PgId(0,2) = "gsf03"
        Else
            '新受発注移行済企業 
            apstrNews_PgId(0,0) = "tsf03"
            apstrNews_PgId(0,1) = "仕入伝票未検品件数"
            apstrNews_PgId(0,2) = "gsf03"
        End If
    End Select
    
    '未処理ﾃﾞｰﾀ取得　～仕入先・企業本部・企業店舗のみ～
    If Trim(Session("ComType")) = CON_SIIRE Or _
        Trim(Session("ComType")) = CON_HONBU Or Trim(Session("ComType")) = CON_TENPO Then
        If Not afNews_SetMisyoriData() Then
            Call asTopErrorHTML(99)
            Exit Sub
        End If
    Else
        '仕入・企業以外は未処理ﾃﾞｰﾀ表示対象外
        apintNews_MishoriFlg = 0
    End If
    
    '勤怠・応援ｴﾗｰﾃﾞｰﾀ取得　～企業本部・企業店舗のみ～
    If Trim(Session("ComType")) = CON_HONBU Or Trim(Session("ComType")) = CON_TENPO Then
        If Not afNews_SetKintaiErrorData() Then
            Call asTopErrorHTML(99)
            Exit Sub
        End If
    Else
        '企業本部・店舗以外は未処理ﾃﾞｰﾀ表示対象外
        apintNews_KintaiErrorFlg = 0
    End If
    
    
    Call asNews_EditHTML()
    
End Sub



Function afNews_GetPortalControl()
'************************************************************************
'*  関数名      : Function afNews_GetPortalControl()
'*  機能概要    : ポータルコントロールマスタ取得
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 7.8.31   新規作成  by 大庭
'************************************************************************
Dim xSql
Dim xTemp()
Dim xCnt
    
    afNews_GetPortalControl = False     '戻値初期化
    
    xSql = "SELECT NEW表示期間, お知らせ表示件数, 掲示板表示件数, ｲﾝﾄﾗ表示件数 "
    xSql = xSql & "  FROM M_ﾎﾟｰﾀﾙｺﾝﾄﾛｰﾙ WITH (NOLOCK) "
    xSql = xSql & " WHERE REC_KEY = 1"
    
    Select Case cfMkArraySearchData(xSql, xCnt, xTemp, False) 
    Case SQL_DATA_NONE
        Call asNews_DisplayMsg(1)
        Exit Function
    Case SQL_NG
        Call asTopErrorHTML(99)
        Call csOutputLogTxt(err.number, "afNews_GetPortalControl(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
        Exit Function
    End Select
    
    apintNews_NewDisplaySpan      = CInt(xTemp(0,0))
    apintNews_OsiraseDisplayCount = CInt(xTemp(1,0))
    apintNews_BBSDisplayCount     = CInt(xTemp(2,0))
    apintNews_IntraDisplayCount   = CInt(xTemp(3,0))
    
    afNews_GetPortalControl = True      '戻値設定
    
End Function



Function afNews_GetMenuTitle()
'************************************************************************
'*  関数名      : Function afNews_GetMenuTitle()
'*  機能概要    : ﾒﾆｭｰ管理ﾃﾞｰﾀの取得、マイメニュー表示判定
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 7.8.31   新規作成  by 大庭
'************************************************************************
Dim xSql        'SQL
Dim xTemp       'Temp
Dim xTempArray()
    
    afNews_GetMenuTitle = False     '戻値初期化
    
    xSql = "SELECT M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号"
    xSql = xSql & ",M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ名"
    xSql = xSql & ",ﾒﾆｭｰ情報1"
    xSql = xSql & " FROM M_ﾒﾆｭｰ管理 WITH (NOLOCK) "
    xSql = xSql & " LEFT JOIN M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ WITH (NOLOCK) "
    xSql = xSql & "   ON  M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 = M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾒﾆｭｰ番号 "
    xSql = xSql & " LEFT JOIN M_ﾒﾆｭｰ表示順 WITH (NOLOCK) "
    xSql = xSql & "   ON  M_ﾒﾆｭｰ管理.企業CD = M_ﾒﾆｭｰ表示順.企業CD "
    xSql = xSql & "   AND M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 = M_ﾒﾆｭｰ表示順.ﾒﾆｭｰ番号 "
    xSql = xSql & " WHERE M_ﾒﾆｭｰ管理.企業CD = " & Session("ComCd") 
    xSql = xSql & "   AND M_ﾒﾆｭｰ管理.ﾕｰｻﾞID = '" & Session("LogonID") & "'"
    xSql = xSql & "   AND ISNULL(ﾒﾆｭｰ情報1,'')<>''"
    xSql = xSql & "   AND ISNULL(M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.携帯ﾒﾆｭｰﾌﾗｸﾞ,0) <> 1"
    '※↓↓ｽﾏｰﾄﾌｫﾝﾒﾆｭｰﾌﾗｸﾞ、ﾀﾌﾞﾚｯﾄﾒﾆｭｰﾌﾗｸﾞは 0:PC専用、1:iOS専用、2:iOSとAndroid共用
    If cfEqDeviceType(G_CON_DEVICE_IPHONE) Then
        'iPhoneの場合
        xSql = xSql & "   AND ISNULL(M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｽﾏｰﾄﾌｫﾝﾒﾆｭｰﾌﾗｸﾞ,0) <> 0"
    ElseIf cfEqDeviceType(G_CON_DEVICE_IPAD) Then
        'iPadの場合
        xSql = xSql & "   AND ISNULL(M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾀﾌﾞﾚｯﾄﾒﾆｭｰﾌﾗｸﾞ,0) <> 0"
    ElseIf cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
        'Android携帯の場合
        xSql = xSql & "   AND ISNULL(M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ｽﾏｰﾄﾌｫﾝﾒﾆｭｰﾌﾗｸﾞ,0) = 2"
    ElseIf cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then
        'Androidタブレットの場合
        xSql = xSql & "   AND ISNULL(M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.ﾀﾌﾞﾚｯﾄﾒﾆｭｰﾌﾗｸﾞ,0) = 2"
    End If
    '※↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑※
    xSql = xSql & " ORDER BY ISNULL(M_ﾒﾆｭｰ表示順.表示順,99999), "
    xSql = xSql & "          M_ﾓｼﾞｭｰﾙﾒﾆｭｰﾏｽﾀ.表示順, "
    xSql = xSql & "          M_ﾒﾆｭｰ管理.ﾒﾆｭｰ番号 "
    'SQL実行
    Select Case cfMkArraySearchData(xSql, xTemp, aparrNews_Title, False)
    Case SQL_DATA_NONE
        Call asNews_DisplayMsg(0)
        Exit Function
    Case SQL_NG
        Call asTopErrorHTML(99)
        Call csOutputLogTxt(err.number, "afNews_GetMenuTitle(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
        Exit Function
    End Select
    
    If apUsingMyMenu = True Then 'ﾏｲﾒﾆｭｰ設定："する"のﾕｰｻﾞの場合のみさらに判定
        xSql = " SELECT TOP 1 ｶﾃｺﾞﾘID "
        xSql = xSql & "  FROM M_マイメニュー設定 WITH (NOLOCK)"
        xSql = xSql & " INNER JOIN M_ﾒﾆｭｰ定義 WITH (NOLOCK)"
        xSql = xSql & "    ON M_ﾏｲﾒﾆｭｰ設定.ﾒﾆｭｰID = M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
        xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.ｻﾌﾞﾒﾆｭｰID = M_ﾒﾆｭｰ定義.ｻﾌﾞﾒﾆｭｰID"
        xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.LinkURL = M_ﾒﾆｭｰ定義.LinkURL"
        xSql = xSql & "  LEFT JOIN ("
        xSql = xSql & "       SELECT * "
        xSql = xSql & "         FROM M_未使用PGﾒﾆｭｰ WITH (NOLOCK)"
        xSql = xSql & "        WHERE 企業CD = " & Session("ComCd")
        xSql = xSql & "          AND ユーザID = '" & Session("LogonID") & "'"
        xSql = xSql & "       ) TMP"
        xSql = xSql & "    ON M_ﾏｲﾒﾆｭｰ設定.企業CD = TMP.企業CD"
        xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.ﾕｰｻﾞID = TMP.ﾕｰｻﾞID"
        xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.ﾒﾆｭｰID = TMP.ﾒﾆｭｰID"
        xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.ｻﾌﾞﾒﾆｭｰID = TMP.ｻﾌﾞﾒﾆｭｰID"
        xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.LinkURL = TMP.LinkURL"
        xSql = xSql & " WHERE M_ﾏｲﾒﾆｭｰ設定.企業CD = " & Session("ComCd") 
        xSql = xSql & "   AND M_ﾏｲﾒﾆｭｰ設定.ﾕｰｻﾞID = '" & Session("LogonID") & "'"
        xSql = xSql & "   AND M_ﾒﾆｭｰ定義.GPID = " & Session("ComType")
        xSql = xSql & "   AND TMP.ﾒﾆｭｰID IS NULL"
        If Trim(Session("ComType")) <> CON_ASPIT Then
            xSql = xSql & " AND M_ﾏｲﾒﾆｭｰ設定.ﾒﾆｭｰID IN ("
            xSql = xSql & "     SELECT ﾒﾆｭｰ番号"
            xSql = xSql & "       FROM M_ユーザ WITH (NOLOCK) "
            xSql = xSql & "      INNER JOIN M_ﾒﾆｭｰ管理 WITH (NOLOCK)"
            xSql = xSql & "         ON M_ユーザ.企業CD = M_ﾒﾆｭｰ管理.企業CD"
            xSql = xSql & "        AND M_ユーザ.ﾕｰｻﾞID = M_ﾒﾆｭｰ管理.ﾕｰｻﾞID"
            xSql = xSql & "      WHERE M_ユーザ.企業CD = " & Session("ComCd")
            xSql = xSql & "        AND M_ユーザ.店舗CD = " & Session("BrcCd") & ")"
        End If
        
        'SQL実行
        Select Case cfMkArraySearchData(xSql,xTemp,xTempArray,False)
        Case SQL_DATA_NONE
            apUsingMyMenu = False
        Case SQL_SUCCESS
            apUsingMyMenu = True
        Case SQL_NG
            Call asTopErrorHTML(99)
            Call csOutputLogTxt(err.number, "afNews_GetMenuTitle(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
            Exit Function
        End Select
        
    End If
    
    afNews_GetMenuTitle = True      '戻値設定
    
End Function



Function afNews_SetKinkyuMsgFlg()
'************************************************************************
'*  関数名      : Function afNews_SetKinkyuMsgFlg()
'*  機能概要    : 緊急連絡先表示ﾒｯｾｰｼﾞﾌﾗｸﾞ設定
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 11.5.18  新規作成 by 池松
'************************************************************************
Dim xIdx
Dim xSql
Dim xCnt
Dim xGetData()
Dim xColKigyo
Dim xColTenpo
Dim xTblName
Dim xGetColName

    afNews_SetKinkyuMsgFlg = False
    
    'お客さま情報更新可か否かをﾁｪｯｸ
    xSql = ""
    xSql = xSql & " SELECT ﾕｰｻﾞID"
    xSql = xSql & "   FROM M_ユーザ WITH (NOLOCK) "
    xSql = xSql & "  WHERE 企業CD = "  & Session("ComCd")
    xSql = xSql & "    AND 店舗CD = "  & Session("BrcCd")
    xSql = xSql & "    AND ﾕｰｻﾞID = '" & Session("LogonID") & "'"
    xSql = xSql & "    AND (お客様情報更新 = 1 OR お客様情報更新 = 2) "
    'SQL実行
    Select Case cfMkArraySearchData(xSql, xCnt, xGetData, False)
    Case SQL_NG        '異常終了
        Call csOutputLogTxt(err.number, "afNews_SetKinkyuMsgFlg(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
        Call asTopErrorHTML(99)
        Exit Function
    Case SQL_DATA_NONE 'データ無し
        apstrNews_OnloadEvent = ""
    Case SQL_SUCCESS
        '緊急連絡先の登録があるか否かをﾁｪｯｸする
        
        '取得先ﾃｰﾌﾞﾙの設定
        Select Case Trim(Session("ComType"))
        Case  CON_HONBU,CON_TENPO '企業本部、企業店舗
            xTblName    = "M_緊急連絡先_企業 WITH (NOLOCK)"
            xColKigyo   = "企業CD"
            xColTenpo   = "店舗CD"
            xGetColName = "FAX"
            
        Case CON_SIIRE            '仕入先
            xTblName    = "M_緊急連絡先_取引先 WITH (NOLOCK)"
            xColKigyo   = "企業CD"
            xColTenpo   = "枝"
            xGetColName = "FAX1"
            
        Case CON_MAKERKBN         'ﾒｰｶｰ
            xTblName    = "M_緊急連絡先_ﾒｰｶｰ WITH (NOLOCK)"
            xColKigyo   = "ASPITﾒｰｶｰCD"
            xColTenpo   = ""
            xGetColName = "FAX"
        End Select
        
        '緊急連絡先ﾃﾞｰﾀ存在ﾁｪｯｸ
        xSql = ""
        xSql = xSql & "SELECT "
        xSql = xSql &     xGetColName & " FROM " & xTblName
        xSql = xSql & " WHERE "
        xSql = xSql &     xColKigyo & "='" &  Session("ComCd") & "' "
        If xColTenpo <> "" Then
            If Trim(Session("ComType")) = CON_SIIRE Then
                '仕入先ﾛｸﾞｲﾝ時
                If Session("BrcCd") = 0 Then
                    '引継ぎ店舗CD=0 ･･･  仕入先(営業所なし)
                    xSql = xSql & " AND "
                    xSql = xSql & "(" & xColTenpo & "=0 OR " & xColTenpo & " IS NULL) "
                Else
                    '引継ぎ店舗CD<>0 ･･･ 営業所
                    xSql = xSql & " AND "
                    xSql = xSql & xColTenpo & "='" & Session("BrcCd") & "' "
                End If
            Else
                '企業本部、店舗､ﾒｰｶｰﾛｸﾞｲﾝ時
                xSql = xSql & " AND "
                xSql = xSql & xColTenpo & "='" & Session("BrcCd") & "' "
            End If
        End If
        
        'SQL実行
        Select Case  cfMkArraySearchData(xSql, xCnt, xGetData, False)
        Case SQL_NG        '異常終了
            Call csOutputLogTxt(err.number, "afNews_SetKinkyuMsgFlg(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
            Call asTopErrorHTML(99)
            Exit Function
        Case SQL_DATA_NONE 'データ無し
            'ポップアップﾒｯｾｰｼﾞ表示対象
            apstrNews_KinkyuFlg = "1"
            apstrNews_OnloadEvent = "asjSubWinOpen('" & apstrNews_KinkyuFlg & "', 0," & apintNews_WaitTime & ");"
        Case SQL_SUCCESS
            '緊急連絡先ﾃﾞｰﾀが存在する
            If IsNull(xGetData(0,0)) Or Trim(xGetData(0,0)) = "" Then
                'FAXが空の場合、未登録(メッセージ表示対象)
                apstrNews_KinkyuFlg = "1"
                apstrNews_OnloadEvent = "asjSubWinOpen('" & apstrNews_KinkyuFlg & "', 0," & apintNews_WaitTime & ");"
            Else
                'FAXが空でない場合、緊急連絡先登録済
                apstrNews_KinkyuFlg = "0"
                apstrNews_OnloadEvent = ""
            End If
        End Select
    End Select
    
    afNews_SetKinkyuMsgFlg = True
    
End Function



Function afNews_GetOsirase(Byval vPopUpFlg)
'************************************************************************
'*  関数名      : Function afSendPwChangeMail()
'*  機能概要    : ユーザにメール送信（パスワード変更時）
'*  引数        : ByVal vPopUpFlg : ポップアップフラグ(IN)
'*              :       0:絞込み無し
'*              :       1:ポップアップに絞込み
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'************************************************************************
Dim xIdx
Dim xSql
Dim xCnt
Dim xTemp()
Dim xKigyoKbn
    
    afNews_GetOsirase = False
    
    Select Case Trim(Session("ComType"))
    Case CON_TENPO,CON_SV   '店舗、SVRは企業本部とする(MP_お知らせ.投稿対象区分=3(企業選択)の場合)
        xKigyoKbn = CON_HONBU
    Case Else
        xKigyoKbn = Session("ComType")
    End Select
    
    xSql = " SELECT DISTINCT "
    If vPopUpFlg = 0 And apintNews_OsiraseDisplayCount <> 0 Then
        xSql = xSql & " TOP " & apintNews_OsiraseDisplayCount
    End If
    xSql = xSql & "   MP_お知らせ.投稿番号 "
    xSql = xSql & " , MP_お知らせ.重要ﾌﾗｸﾞ "
    xSql = xSql & " , MP_お知らせ.更新日付 "
    xSql = xSql & " , ISNULL(MP_お知らせ.ﾌｧｲﾙ名1K,'') "
    xSql = xSql & " , MP_お知らせ.掲載開始日 "
    xSql = xSql & " , MP_お知らせ.ﾀｲﾄﾙ "
    xSql = xSql & " , MP_お知らせ.ｻﾌﾞﾀｲﾄﾙ "
    xSql = xSql & " FROM MP_お知らせ WITH (NOLOCK) "
    If vPopUpFlg = 1 Then
        xSql = xSql & " LEFT JOIN "
        xSql = xSql & "      (SELECT * "
        xSql = xSql & "         FROM M_お知らせ表示済ﾕｰｻﾞ WITH (NOLOCK) "
        xSql = xSql & "        WHERE 企業CD = " & Session("ComCd")
        xSql = xSql & "          AND 店舗CD = " & Session("BrcCd")
        xSql = xSql & "          AND ﾕｰｻﾞID = '" & Session("LogonID") & "'"
        xSql = xSql & "      ) AS M_お知らせ表示済ﾕｰｻﾞ "
        xSql = xSql & "   ON MP_お知らせ.投稿番号 = M_お知らせ表示済ﾕｰｻﾞ.投稿番号 "
    End If
    If Trim(Session("ComType")) <> CON_ASPIT Then
        xSql = xSql & " LEFT JOIN M_お知らせ投稿先 WITH (NOLOCK) "
        xSql = xSql & "   ON MP_お知らせ.投稿番号 = M_お知らせ投稿先.投稿番号 "
    End If
    xSql = xSql & " WHERE 掲載開始日 <= '" & apstrNews_SysDate & "' "  '現在掲載中のもの
    xSql = xSql & "   AND 掲載終了日 >= '" & apstrNews_SysDate & "'"
    If Trim(Session("ComType")) <> CON_ASPIT Then
        xSql = xSql & " AND ( MP_お知らせ.投稿対象区分 = 1 "                '1：全利用者向け
        xSql = xSql & "       OR "
        xSql = xSql & "       ( MP_お知らせ.投稿対象区分 = 2 "              '2：利用者区分向け
        xSql = xSql & "         AND "
        xSql = xSql & "         M_お知らせ投稿先.利用区分 = " & Session("ComType")
        xSql = xSql & "       )"
        xSql = xSql & "       OR "
        xSql = xSql & "       ( MP_お知らせ.投稿対象区分 = 3 "              '3：企業向け
        xSql = xSql & "         AND "
        xSql = xSql & "         M_お知らせ投稿先.企業区分 = " & xKigyoKbn
        xSql = xSql & "         AND "
        xSql = xSql & "         M_お知らせ投稿先.企業CD = " & Session("ComCd")
        xSql = xSql & "         AND "
        xSql = xSql & "         M_お知らせ投稿先.店舗CD = 0 "
        xSql = xSql & "       ) "
        xSql = xSql & "       OR "
        xSql = xSql & "       ( MP_お知らせ.投稿対象区分 = 4 "              '4：ﾒﾆｭｰ向け
        xSql = xSql & "         AND "
        xSql = xSql & "         M_お知らせ投稿先.企業CD = 0 "
        xSql = xSql & "         AND "
        xSql = xSql & "         M_お知らせ投稿先.ﾒﾆｭｰ番号 IN "
        xSql = xSql & "           (SELECT ﾒﾆｭｰ番号 "
        xSql = xSql & "              FROM M_ﾒﾆｭｰ管理 WITH (NOLOCK) "
        xSql = xSql & "             WHERE 企業CD = " & Session("ComCd")
        xSql = xSql & "               AND ﾕｰｻﾞID = '" & Session("LogonID") & "'"
        xSql = xSql & "           ) "
        xSql = xSql & "       ) "
        xSql = xSql & "       OR "
        xSql = xSql & "       ( MP_お知らせ.投稿対象区分 = 5 "              '5：ﾕｰｻﾞ向け
        xSql = xSql & "         AND "
        xSql = xSql & "         M_お知らせ投稿先.企業区分 = " & Session("ComType")
        xSql = xSql & "         AND "
        xSql = xSql & "         M_お知らせ投稿先.企業CD = " & Session("ComCd")
        xSql = xSql & "         AND "
        xSql = xSql & "         M_お知らせ投稿先.店舗CD = " & Session("BrcCd")
        xSql = xSql & "         AND "
        xSql = xSql & "         M_お知らせ投稿先.ﾕｰｻﾞID = '" & Session("LogonID") & "'"
        xSql = xSql & "       ) "
        xSql = xSql & "     ) "
    End If
    If vPopUpFlg = 1 Then
        xSql = xSql & " AND MP_お知らせ.ﾎﾟｯﾌﾟｱｯﾌﾟﾌﾗｸﾞ = 1 "
        xSql = xSql & " AND M_お知らせ表示済ﾕｰｻﾞ.投稿番号 IS NULL"  '既読でないこと
    End If
    xSql = xSql & " ORDER BY 5 DESC "
    xSql = xSql & "        , 3 DESC "
    
    Select Case  cfMkArraySearchData(xSql, apintNews_OsiraseCnt, aparrNews_OsiraseData, False)
    Case SQL_NG         '異常終了
        Call csOutputLogTxt(err.number, "afNews_GetOsirase(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
        Call asTopErrorHTML(99)
        Exit Function
    Case SQL_DATA_NONE  'データ無し
        apstrNews_PopupOsirase=""
    Case SQL_SUCCESS
        If vPopUpFlg = 1 Then
            'ﾎﾟｯﾌﾟｱｯﾌﾟするお知らせの投稿番号をｶﾝﾏ編集値にて保存
            For xIdx = 0 To Ubound(aparrNews_OsiraseData,2)
                If xIdx = 0 Then
                    apstrNews_PopupOsirase = aparrNews_OsiraseData(0,xIdx)
                Else
                    apstrNews_PopupOsirase = apstrNews_PopupOsirase & ", " & aparrNews_OsiraseData(0,xIdx)
                End If
            Next
            If Cstr(Session("ComType")) <> CON_ASPIT Then   '管理者の場合はﾎﾟｯﾌﾟｱｯﾌﾟ表示しない
                apstrNews_OnloadEvent = "asjSubWinOpen('" & apstrNews_KinkyuFlg & "'," & apintNews_OsiraseCnt & "," & apintNews_WaitTime & ");"
            End If
        End If
    End Select
    
    afNews_GetOsirase = True
    
End Function



Function afNews_GetCountByStatus()
'************************************************************************
'*  関数名      : Function afNews_GetCountByStatus()
'*  機能概要    : 未回答件数、回答待ち件数取得
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'************************************************************************
Dim xSql
Dim xTemp
Dim xKigyoKbn
    
    afNews_GetCountByStatus = False
    
    Select Case Trim(Session("ComType"))
    Case CON_TENPO,CON_SV   '店舗、SVRは企業本部とする
        xKigyoKbn = CON_HONBU
    Case else
        xKigyoKbn = Session("ComType")
    End Select
    
    '未回答件数
    xSql = " SELECT COUNT(DISTINCT 投稿番号) "
    xSql = xSql & "  FROM ( "
    '    新規投稿の未回答
    xSql = xSql & "        SELECT MP_掲示板新規.投稿番号"
    xSql = xSql & "          FROM M_掲示板ｽﾃｰﾀｽ WITH (NOLOCK)"
    xSql = xSql & "          LEFT JOIN MP_掲示板新規 WITH (NOLOCK)"
    xSql = xSql & "            ON M_掲示板ｽﾃｰﾀｽ.投稿番号 = MP_掲示板新規.投稿番号"
    xSql = xSql & "         WHERE 掲載期間開始日 <= '" & apstrNews_SysDate & "' "  '現在掲載中のもの
    xSql = xSql & "           AND 掲載期間終了日 >= '" & apstrNews_SysDate & "'"
    xSql = xSql & "           AND (ISNULL(回答期限日,'') = '' OR 回答期限日 >= '" & apstrNews_SysDate & "')"
    xSql = xSql & "           AND NOT(    MP_掲示板新規.企業区分 = " & xKigyoKbn
    xSql = xSql & "                   AND MP_掲示板新規.企業CD = " & Session("ComCd")
    xSql = xSql & "                   AND MP_掲示板新規.店舗CD = " & Session("BrcCd") & ")"
    xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.投稿先企業区分 = " & xKigyoKbn
    xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.投稿先企業CD = " & Session("ComCd")
    xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.投稿先店舗CD = " & Session("BrcCd")
    xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.連番 = 0 "
    xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.回答ﾌﾗｸﾞ = 0 "
    xSql = xSql & "           AND MP_掲示板新規.要回答ﾌﾗｸﾞ = 1 "
    xSql = xSql & "        UNION "
    '    回答の未回答
    xSql = xSql & "        SELECT MP_掲示板新規.投稿番号 "
    xSql = xSql & "         FROM MP_掲示板回答 WITH (NOLOCK)"
    xSql = xSql & "         LEFT JOIN MP_掲示板新規 WITH (NOLOCK)"
    xSql = xSql & "           ON MP_掲示板回答.投稿番号 = MP_掲示板新規.投稿番号"
    xSql = xSql & "        WHERE 掲載期間開始日 <= '" & apstrNews_SysDate & "' "  '現在掲載中のもの
    xSql = xSql & "          AND 掲載期間終了日 >= '" & apstrNews_SysDate & "'"
    xSql = xSql & "          AND (ISNULL(回答期限日,'') = '' OR 回答期限日 >= '" & apstrNews_SysDate & "')"
    xSql = xSql & "          AND (    MP_掲示板回答.回答先企業区分 = " & xKigyoKbn 
    xSql = xSql & "               AND MP_掲示板回答.回答先企業CD = " & Session("ComCd")
    xSql = xSql & "               AND MP_掲示板回答.回答先店舗CD = " & Session("BrcCd") & ")"
    xSql = xSql & "          AND MP_掲示板回答.回答ﾌﾗｸﾞ = 0 "
    xSql = xSql & "          AND MP_掲示板回答.要回答ﾌﾗｸﾞ = 1 "
    xSql = xSql & "       ) M_未回答"
    Select Case  cfGetSearchData(xSql,apintNews_IntMikaitoCnt,False)
    Case SQL_NG         '異常終了
        Call csOutputLogTxt(err.number, "afNews_GetCountByStatus(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
        Call asTopErrorHTML(99)
        Exit Function
    Case SQL_DATA_NONE  'データ無し
        apintNews_IntMikaitoCnt = "0"
    Case SQL_SUCCESS
    End Select
    
    
    '回答待ち件数
    xSql = " SELECT COUNT(DISTINCT 投稿番号) "
    xSql = xSql & "  FROM ( "
    '    新規投稿の回答待ち
    xSql = xSql & "        SELECT MP_掲示板新規.投稿番号"
    xSql = xSql & "          FROM M_掲示板ｽﾃｰﾀｽ WITH (NOLOCK)"
    xSql = xSql & "          LEFT JOIN MP_掲示板新規 WITH (NOLOCK)"
    xSql = xSql & "            ON M_掲示板ｽﾃｰﾀｽ.投稿番号 = MP_掲示板新規.投稿番号"
    xSql = xSql & "         WHERE 掲載期間開始日 <= '" & apstrNews_SysDate & "' "  '現在掲載中のもの
    xSql = xSql & "           AND 掲載期間終了日 >= '" & apstrNews_SysDate & "'"
    xSql = xSql & "           AND (ISNULL(回答期限日,'') = '' OR 回答期限日 >= '" & apstrNews_SysDate & "')"
    xSql = xSql & "           AND (    MP_掲示板新規.企業区分 = " & xKigyoKbn
    xSql = xSql & "                AND MP_掲示板新規.企業CD = " & Session("ComCd")
    xSql = xSql & "                AND MP_掲示板新規.店舗CD = " & Session("BrcCd") & ")"
    xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.投稿元企業区分 = " & xKigyoKbn
    xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.投稿元企業CD = " & Session("ComCd")
    xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.投稿元店舗CD = " & Session("BrcCd")
    xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.回答ﾌﾗｸﾞ = 0 "
    xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.連番 = 0 "
    xSql = xSql & "           AND MP_掲示板新規.要回答ﾌﾗｸﾞ = 1 "
    xSql = xSql & "        UNION "
    '    回答の回答待ち
    xSql = xSql & "        SELECT MP_掲示板新規.投稿番号 "
    xSql = xSql & "          FROM MP_掲示板回答 WITH (NOLOCK)"
    xSql = xSql & "          LEFT JOIN MP_掲示板新規 WITH (NOLOCK)"
    xSql = xSql & "            ON MP_掲示板回答.投稿番号 = MP_掲示板新規.投稿番号"
    xSql = xSql & "         WHERE 掲載期間開始日 <= '" & apstrNews_SysDate & "' "  '現在掲載中のもの
    xSql = xSql & "           AND 掲載期間終了日 >= '" & apstrNews_SysDate & "'"
    xSql = xSql & "           AND (ISNULL(回答期限日,'') = '' OR 回答期限日 >= '" & apstrNews_SysDate & "')"
    xSql = xSql & "           AND (    MP_掲示板回答.回答元企業区分 = " & xKigyoKbn 
    xSql = xSql & "                AND MP_掲示板回答.回答元企業CD = " & Session("ComCd")
    xSql = xSql & "                AND MP_掲示板回答.回答元店舗CD = " & Session("BrcCd") & ")"
    xSql = xSql & "           AND MP_掲示板回答.回答ﾌﾗｸﾞ = 0 "
    xSql = xSql & "           AND MP_掲示板回答.要回答ﾌﾗｸﾞ = 1 "
    xSql = xSql & "       ) M_回答待ち"
    
    Select Case  cfGetSearchData(xSql, apintNews_IntMachiCnt, False)
    Case SQL_NG         '異常終了
        Call csOutputLogTxt(err.number, "afNews_GetCountByStatus(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
        Call asTopErrorHTML(99)
        Exit Function
    Case SQL_DATA_NONE  'データ無し
        apintNews_IntMachiCnt = "0"
    Case SQL_SUCCESS
    End Select
    
    afNews_GetCountByStatus = true
    
End Function



Function afNews_GetBBSSend()
'************************************************************************
'*  関数名      : Function afNews_GetBBSSend()
'*  機能概要    : 掲示板情報を取得する
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'************************************************************************
Dim xIdx
Dim xSql
Dim xCnt
Dim xTemp()
Dim xKigyoKbn

    afNews_GetBBSSend = False
    
    Select Case Trim(Session("ComType")) 
    Case CON_TENPO,CON_SV   '店舗、SVRは企業本部とする
        xKigyoKbn = CON_HONBU
    Case Else
        xKigyoKbn = Session("ComType") 
    End Select 
    
    xSql = " SELECT "
    If apintNews_BBSDisplayCount <> 0 Then
        xSql = xSql & " TOP " & apintNews_BBSDisplayCount 
    End If
    xSql = xSql & " MP_掲示板新規.投稿番号,MP_掲示板新規.重要ﾌﾗｸﾞ,MP_掲示板新規.更新日付,MP_掲示板新規.添付ﾌﾗｸﾞ,"
    xSql = xSql & " MP_掲示板新規.掲載期間開始日,M_投稿先名称.投稿先名称,"
    xSql = xSql & " isnull(M_回答待ち.投稿番号,'0'),MP_掲示板新規.ﾀｲﾄﾙ,MP_掲示板新規.内容"
    '自投稿分の掲示板取得
    xSql = xSql & " FROM (SELECT * "
    xSql = xSql & "         FROM MP_掲示板新規 WITH (NOLOCK)"
    xSql = xSql & "        WHERE 掲示板種類 = 9"
    xSql = xSql & "          AND 企業区分 = " & xKigyoKbn
    xSql = xSql & "          AND 企業CD = " & Session("ComCd")
    xSql = xSql & "          AND 店舗CD = " & Session("BrcCd") 
    xSql = xSql & "          AND 掲載期間開始日 <= '" & apstrNews_SysDate & "'"  '現在掲載中のもの
    xSql = xSql & "          AND 掲載期間終了日 >= '" & apstrNews_SysDate & "'"
    xSql = xSql & "      ) MP_掲示板新規 "
    '回答待ち判定用クエリ
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "      ( "
    '                     新規投稿の回答待ち
    xSql = xSql & "       SELECT M_掲示板ｽﾃｰﾀｽ.投稿番号 "
    xSql = xSql & "         FROM M_掲示板ｽﾃｰﾀｽ WITH (NOLOCK) "
    xSql = xSql & "         LEFT JOIN MP_掲示板新規 WITH (NOLOCK) "
    xSql = xSql & "           ON M_掲示板ｽﾃｰﾀｽ.投稿番号 = MP_掲示板新規.投稿番号 "
    xSql = xSql & "        WHERE MP_掲示板新規.要回答ﾌﾗｸﾞ = 1 "
    xSql = xSql & "          AND M_掲示板ｽﾃｰﾀｽ.連番 = 0 "
    xSql = xSql & "          AND M_掲示板ｽﾃｰﾀｽ.回答ﾌﾗｸﾞ = 0 "
    xSql = xSql & "          AND ( ISNULL(回答期限日,'') = '' "
    xSql = xSql & "                OR "
    xSql = xSql & "                回答期限日 >= '" & apstrNews_SysDate & "')"
    xSql = xSql & "        UNION "
    '                      回答の回答待ち
    xSql = xSql & "       SELECT MP_掲示板回答.投稿番号 "
    xSql = xSql & "         FROM MP_掲示板回答 WITH (NOLOCK) "
    xSql = xSql & "         LEFT JOIN MP_掲示板新規 WITH (NOLOCK) "
    xSql = xSql & "           ON  MP_掲示板回答.投稿番号 = MP_掲示板新規.投稿番号 "
    xSql = xSql & "        WHERE MP_掲示板回答.回答元企業区分 = " & xKigyoKbn
    xSql = xSql & "          AND MP_掲示板回答.回答元企業CD = " & Session("ComCd")
    xSql = xSql & "          AND MP_掲示板回答.回答元店舗CD = " & Session("BrcCd")
    xSql = xSql & "          AND MP_掲示板回答.要回答ﾌﾗｸﾞ = 1 "
    xSql = xSql & "          AND MP_掲示板回答.回答ﾌﾗｸﾞ = 0 "
    xSql = xSql & "          AND ( ISNULL(回答期限日,'') = '' "
    xSql = xSql & "                OR "
    xSql = xSql & "                回答期限日 >= '" & apstrNews_SysDate & "')"
    xSql = xSql & "      ) M_回答待ち "
    xSql = xSql & "   ON MP_掲示板新規.投稿番号 = M_回答待ち.投稿番号"
    '投稿先名取得用クエリ
    xSql = xSql & " LEFT JOIN "
    xSql = xSql & "      ("
    xSql = xSql & "       SELECT M_投稿先名称.投稿番号 "
    xSql = xSql & "            , 投稿先名称 + CASE WHEN 投稿先件数 = 1 THEN ' へ' ELSE '（他）へ' END 投稿先名称 "
    xSql = xSql & "         FROM ("
    xSql = xSql & "               SELECT ROW_NUMBER() OVER(PARTITION BY M_掲示板投稿先.投稿番号 "
    xSql = xSql & "                                            ORDER BY M_投稿先名称.企業区分 "
    xSql = xSql & "                                                   , M_投稿先名称.企業CD DESC "
    xSql = xSql & "                                                   , M_投稿先名称.店舗CD DESC) 優先順位 "
    xSql = xSql & "                    , M_掲示板投稿先.* "
    xSql = xSql & "                    , M_投稿先名称.* "
    xSql = xSql & "                 FROM M_掲示板投稿先 WITH (NOLOCK) "
    '↓レスポンスアップのため、条件を追加 Rev 13.2.25↓
    xSql = xSql & "                INNER JOIN "
    xSql = xSql & "                     (SELECT * "
    xSql = xSql & "                        FROM MP_掲示板新規 WITH (NOLOCK)"
    xSql = xSql & "                       WHERE 掲示板種類 = 9"
    xSql = xSql & "                         AND 企業区分 = " & xKigyoKbn
    xSql = xSql & "                         AND 企業CD = " & Session("ComCd")
    xSql = xSql & "                         AND 店舗CD = " & Session("BrcCd") 
    xSql = xSql & "                         AND 掲載期間開始日 <= '" & apstrNews_SysDate & "'"  '現在掲載中のもの
    xSql = xSql & "                         AND 掲載期間終了日 >= '" & apstrNews_SysDate & "'"
    xSql = xSql & "                     ) MP_掲示板新規 "
    xSql = xSql & "                   ON MP_掲示板新規.投稿番号 = M_掲示板投稿先.投稿番号 "
    '↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑↑
    xSql = xSql & "                 LEFT JOIN "
    xSql = xSql & "                     ( "
    Select Case Trim(Session("ComType"))
    Case CON_SIIRE        '仕入先ログイン時
        xSql = xSql &                  " SELECT 3 AS 企業区分,999999999 企業CD,99999 店舗CD,'全外食企業様' 投稿先名称 "
        xSql = xSql &                  " UNION "
        xSql = xSql &                  " SELECT 3 AS 企業区分,M_企業.企業CD,99999 店舗CD,M_企業.企業略称 投稿先名称 "
        xSql = xSql &                  "   FROM M_企業 WITH (NOLOCK) "
        xSql = xSql &                  " UNION "
        xSql = xSql &                  " SELECT 3 AS 企業区分,M_企業.企業CD,M_店舗.店舗CD,M_企業.企業略称 + M_店舗.店舗名称 投稿先名称 "
        xSql = xSql &                  "   FROM M_企業 WITH (NOLOCK) "
        xSql = xSql &                  "  INNER JOIN M_店舗 WITH (NOLOCK) "
        xSql = xSql &                  "     ON M_企業.企業CD = M_店舗.企業CD "
        xSql = xSql &                  " UNION "
        xSql = xSql &                  " SELECT 6 AS 企業区分,999999999 企業CD,99999 店舗CD,'全メーカー様' 投稿先名称 "
'       xSql = xSql &                  "   FROM M_ﾒｰｶｰ WITH (NOLOCK) "
        xSql = xSql &                  " UNION "
        xSql = xSql &                  " SELECT 6 AS 企業区分,M_ﾒｰｶｰ.ASPITﾒｰｶｰCD 企業CD,0 店舗CD,M_ﾒｰｶｰ.ﾒｰｶｰ名称 投稿先名称 "
        xSql = xSql &                  "   FROM M_ﾒｰｶｰ WITH (NOLOCK) "
        
    Case CON_HONBU,CON_SV '企業（本部）ログイン時
        xSql = xSql &                  " SELECT 2 AS 企業区分,999999999 企業CD,99999 店舗CD,'全仕入先様' 投稿先名称 "
        xSql = xSql &                  " UNION "
        xSql = xSql &                  " SELECT 2 AS 企業区分,M_仕入先.仕入先CD,99999 店舗CD,M_仕入先.仕入先略称 + '(全営業所)' 投稿先名称 "
        xSql = xSql &                  "   FROM M_仕入先 WITH (NOLOCK) "
        xSql = xSql &                  " UNION "
        xSql = xSql &                  " SELECT 2 AS 企業区分,M_仕入先.仕入先CD,M_仕入先営業所.営業所CD 店舗CD,M_仕入先.仕入先略称 + M_仕入先営業所.営業所名称 投稿先名称 "
        xSql = xSql &                  "   FROM  M_仕入先 WITH (NOLOCK) "
        xSql = xSql &                  "  INNER JOIN M_仕入先営業所 WITH (NOLOCK) "
        xSql = xSql &                  "     ON M_仕入先.仕入先CD = M_仕入先営業所.仕入先CD "
        xSql = xSql &                  " UNION "
        xSql = xSql &                  " SELECT 2 AS 企業区分,M_仕入先.仕入先CD,0 店舗CD,M_仕入先.仕入先略称 投稿先名称 "
        xSql = xSql &                  "   FROM M_仕入先 WITH (NOLOCK) "
        xSql = xSql &                  " UNION "
        xSql = xSql &                  " SELECT 3 AS 企業区分,999999999 企業CD,99999 店舗CD,'全FC企業様' 投稿先名称 "
        xSql = xSql &                  " UNION "
        xSql = xSql &                  " SELECT 3 AS 企業区分,M_企業.企業CD,99999 店舗CD,M_企業.企業略称 投稿先名称 "
        xSql = xSql &                  "   FROM M_企業 WITH (NOLOCK) "
        xSql = xSql &                  " UNION "
        xSql = xSql &                  " SELECT 3 AS 企業区分,M_企業.企業CD,M_店舗.店舗CD,M_企業.企業略称 + M_店舗.店舗名称 投稿先名称 "
        xSql = xSql &                  "   FROM M_企業 WITH (NOLOCK) "
        xSql = xSql &                  "  INNER JOIN M_店舗 WITH (NOLOCK) "
        xSql = xSql &                  "     ON M_企業.企業CD = M_店舗.企業CD "
        
    Case CON_TENPO        '企業（店舗）ログイン時
        xSql = xSql &                  " SELECT 2 AS 企業区分,999999999 企業CD,99999 店舗CD,'全仕入先様' 投稿先名称 "
        xSql = xSql &                  " UNION "
        xSql = xSql &                  " SELECT 2 AS 企業区分,M_仕入先.仕入先CD,99999 店舗CD,M_仕入先.仕入先略称 + '(全営業所)' 投稿先名称 "
        xSql = xSql &                  "   FROM M_仕入先 WITH (NOLOCK) "
        xSql = xSql &                  " UNION "
        xSql = xSql &                  " SELECT 2 AS 企業区分,M_仕入先.仕入先CD,M_仕入先営業所.営業所CD 店舗CD,M_仕入先.仕入先略称 + M_仕入先営業所.営業所名称 投稿先名称 "
        xSql = xSql &                  "   FROM M_仕入先 WITH (NOLOCK) "
        xSql = xSql &                  "  INNER JOIN M_仕入先営業所 WITH (NOLOCK) "
        xSql = xSql &                  "     ON M_仕入先.仕入先CD = M_仕入先営業所.仕入先CD "
        xSql = xSql &                  " UNION "
        xSql = xSql &                  " SELECT 2 AS 企業区分,M_仕入先.仕入先CD,0 店舗CD,M_仕入先.仕入先略称 投稿先名称 "
        xSql = xSql &                  "   FROM M_仕入先 WITH (NOLOCK) "
        
    Case CON_MAKERKBN     'メーカーログイン時
        xSql = xSql &                  " SELECT 2 AS 企業区分,999999999 企業CD,99999 店舗CD,'全取引先様' 投稿先名称 "
        xSql = xSql &                  " UNION "
        xSql = xSql &                  " SELECT 2 AS 企業区分,M_仕入先.仕入先CD,99999 店舗CD,M_仕入先.仕入先略称 + '(全営業所)' 投稿先名称 "
        xSql = xSql &                  "   FROM M_仕入先 WITH (NOLOCK) "
        xSql = xSql &                  " UNION "
        xSql = xSql &                  " SELECT 2 AS 企業区分,M_仕入先.仕入先CD,M_仕入先営業所.営業所CD 店舗CD,M_仕入先.仕入先略称 + M_仕入先営業所.営業所名称 投稿先名称 "
        xSql = xSql &                  "   FROM M_仕入先 WITH (NOLOCK) "
        xSql = xSql &                  "  INNER JOIN M_仕入先営業所 WITH (NOLOCK) "
        xSql = xSql &                  "     ON M_仕入先.仕入先CD = M_仕入先営業所.仕入先CD "
        xSql = xSql &                  " UNION "
        xSql = xSql &                  " SELECT 2 AS 企業区分,M_仕入先.仕入先CD,0 店舗CD,M_仕入先.仕入先略称 投稿先名称 "
        xSql = xSql &                  "   FROM M_仕入先 WITH (NOLOCK) "
    End Select
    xSql = xSql & "                     ) AS M_投稿先名称 "
    xSql = xSql & "                   ON M_掲示板投稿先.投稿先企業区分 = M_投稿先名称.企業区分 "
    xSql = xSql & "                  AND M_掲示板投稿先.投稿先企業CD = M_投稿先名称.企業CD "
    xSql = xSql & "                  AND M_掲示板投稿先.投稿先店舗CD = M_投稿先名称.店舗CD "
    xSql = xSql & "              ) M_投稿先名称"
    xSql = xSql & "         LEFT JOIN "
    xSql = xSql & "             ( "
    xSql = xSql & "              SELECT 投稿番号, COUNT(投稿番号) 投稿先件数 "
    xSql = xSql & "                FROM M_掲示板投稿先 WITH (NOLOCK) "
    xSql = xSql & "               GROUP BY 投稿番号 "
    xSql = xSql & "             ) M_投稿先件数 "
    xSql = xSql & "           ON M_投稿先名称.投稿番号 = M_投稿先件数.投稿番号 "
    xSql = xSql & "        WHERE 優先順位 = 1 "
    xSql = xSql & "      ) M_投稿先名称 "
    xSql = xSql & "   ON MP_掲示板新規.投稿番号 = M_投稿先名称.投稿番号 "
    xSql = xSql & " ORDER BY MP_掲示板新規.掲載期間開始日 DESC "
    xSql = xSql & "        , MP_掲示板新規.更新日付 DESC "
    
    Select Case  cfMkArraySearchData(xSql, apintNews_BBSSendCnt, aparrNews_BBSSendData, False)
    Case SQL_NG        '異常終了
        Call csOutputLogTxt(err.number, "afNews_GetBBSSend(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
        Call asTopErrorHTML(99)
        Exit Function
    Case SQL_DATA_NONE 'データ無し
    Case SQL_SUCCESS
        For xIdx = 0 To apintNews_BBSSendCnt - 1
            If apsreNews_BBSSendAllCd = "" Then
                apsreNews_BBSSendAllCd = aparrNews_BBSSendData(0,xIdx)
            Else
                apsreNews_BBSSendAllCd = apsreNews_BBSSendAllCd & "," & aparrNews_BBSSendData(0,xIdx)
            End If
        Next
    End Select
    
    afNews_GetBBSSend = True
    
End Function



Function afNews_CheckBBSReceive(byval vTaisyoFlg)
'************************************************************************
'*  関数名      : Function afNews_CheckBBSReceive()
'*  機能概要    : 関連する取引先があるかの判定（項目自体の表示／非表示を制御）
'*  引数        : ByVal vTaisyoFlg : ？？？？(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'************************************************************************
Dim xSql
Dim xTemp
    
    afNews_CheckBBSReceive = False
    
    '関連する取引先があるかの判定（項目自体の表示／非表示を制御）
    Select Case Trim(Session("ComType"))
    Case CON_SIIRE      '仕入先ログイン時
        
        If vTaisyoFlg = 1 Then  '1回目→企業との関連
            xSql = "SELECT M_企業仕入先.企業CD "
            xSql = xSql & "  FROM M_企業仕入先 WITH (NOLOCK) "
            xSql = xSql & " INNER JOIN M_企業選択 WITH (NOLOCK)"
            xSql = xSql & "    ON M_企業仕入先.企業CD = M_企業選択.企業CD"
            xSql = xSql & "   AND M_企業仕入先.仕入先CD = M_企業選択.仕入先CD"
            xSql = xSql & " WHERE M_企業仕入先.仕入先CD = " & Session("ComCd")
            Select Case  cfGetSearchData(xSql, xTemp, False)
            Case SQL_NG         '異常終了
                Call csOutputLogTxt(err.number, "afNews_CheckBBSReceive(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
                Call asTopErrorHTML(99)
                Exit Function
            Case SQL_DATA_NONE  'データ無し
                apstrNews_BBSReceive1Title = ""
            Case SQL_SUCCESS
                apstrNews_BBSReceive1Title = "外食企業様からのメッセージ"
            End Select
        Else
            xSql = " SELECT 関連仕入先CD "
            xSql = xSql & "  FROM M_ﾒｰｶｰ仕入先 WITH (NOLOCK) "
            xSql = xSql & " WHERE 関連仕入先CD = " & Session("ComCd")
            Select Case  cfGetSearchData(xSql, xTemp, False)
            Case SQL_NG         '異常終了
                Call csOutputLogTxt(err.number, "afNews_CheckBBSReceive(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
                Call asTopErrorHTML(99)
                Exit Function
            Case SQL_DATA_NONE  'データ無し
                apstrNews_BBSReceive2Title = ""
            Case SQL_SUCCESS
                apstrNews_BBSReceive2Title = "メーカー様からのメッセージ"
            End Select
        End If
        
    Case CON_HONBU,CON_SV,CON_TENPO '企業（本部）ログイン時 
        
        If vTaisyoFlg = 1 Then  '1回目→仕入先関連
            xSql = "SELECT M_企業仕入先.企業CD "
            xSql = xSql & "  FROM M_企業仕入先 WITH (NOLOCK) "
            xSql = xSql & " INNER JOIN M_企業選択 WITH (NOLOCK)"
            xSql = xSql & "    ON M_企業仕入先.企業CD = M_企業選択.企業CD"
            xSql = xSql & "   AND M_企業仕入先.仕入先CD = M_企業選択.仕入先CD"
            xSql = xSql & " WHERE M_企業仕入先.企業CD = " & Session("ComCd")
            Select Case  cfGetSearchData(xSql, xTemp, False)
            Case SQL_NG         '異常終了
                Call csOutputLogTxt(err.number, "afNews_CheckBBSReceive(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
                Call asTopErrorHTML(99)
                Exit Function
            Case SQL_DATA_NONE  'データ無し
                apstrNews_BBSReceive1Title = ""
            Case SQL_SUCCESS
                apstrNews_BBSReceive1Title = "仕入先様からのメッセージ"
            End Select
        Else
            xSql = " SELECT 企業CD "
            xSql = xSql & "  FROM M_店舗 WITH (NOLOCK)"
            xSql = xSql & " WHERE ( FCｵｰﾅｰ企業CD = " & Session("ComCd")
            xSql = xSql & "         OR "
            xSql = xSql & "         FCｻﾞｰ企業CD = " & Session("ComCd") & ")"
            xSql = xSql & "    OR ( 企業CD = " & Session("ComCd")
            xSql = xSql & "         AND "
            xSql = xSql & "         ( FCｵｰﾅｰ企業CD <> 0 OR FCｻﾞｰ企業CD <> 0 ) ) "
            Select Case  cfGetSearchData(xSql, xTemp, False)
            Case SQL_NG         '異常終了
                Call csOutputLogTxt(err.number, "afNews_CheckBBSReceive(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
                Call asTopErrorHTML(99)
                Exit Function
            Case SQL_DATA_NONE  'データ無し
                apstrNews_BBSReceive2Title = ""
            Case SQL_SUCCESS
                apstrNews_BBSReceive2Title = "FC企業様からのメッセージ"
            End Select
        End If
        
    Case CON_MAKERKBN     'メーカーログイン時
        
        xSql = "SELECT AspitﾒｰｶｰCD "
        xSql = xSql & "  FROM M_ﾒｰｶｰ仕入先 WITH (NOLOCK) "
        xSql = xSql & " WHERE AspitﾒｰｶｰCD = " & Session("ComCd")
        Select Case  cfGetSearchData(xSql, xTemp, False)
        Case SQL_NG         '異常終了
            Call csOutputLogTxt(err.number, "afNews_CheckBBSReceive(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
            Call asTopErrorHTML(99)
            Exit Function
        Case SQL_DATA_NONE  'データ無し
            apstrNews_BBSReceive1Title = ""
        Case SQL_SUCCESS
            apstrNews_BBSReceive1Title = "取引先様からのメッセージ"
        End Select
        
    End Select
    
    '正常終了
    afNews_CheckBBSReceive = True
    
End Function



Function afNews_GetBBSReceive(byval vTaisyoFlg)
'************************************************************************
'*  関数名      : Function afNews_GetBBSReceive()
'*  機能概要    : 投稿された掲示板取得
'*  引数        : ByVal vTaisyoFlg : ？？？？(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'************************************************************************
Dim xIdx
Dim xSql
Dim xCnt
Dim xTemp()
Dim xKigyoKbn
    
    afNews_GetBBSReceive = False
    
    Select Case Trim(Session("ComType"))
    Case CON_TENPO,CON_SV   '店舗、SVRは企業本部とする
        xKigyoKbn = CON_HONBU
    Case Else
        xKigyoKbn = Session("ComType")
    End Select
    
    
    'SQL作成
    xSql = ""
    xSql = xSql & "SELECT "
    If apintNews_BBSDisplayCount <> 0 Then
        xSql = xSql & " TOP " & apintNews_BBSDisplayCount 
    End If
    xSql = xSql & "       MP_掲示板新規.投稿番号"
    xSql = xSql & "     , MP_掲示板新規.重要ﾌﾗｸﾞ"
    xSql = xSql & "     , MP_掲示板新規.更新日付"
    xSql = xSql & "     , MP_掲示板新規.添付ﾌﾗｸﾞ"
    xSql = xSql & "     , MP_掲示板新規.掲載期間開始日"
    xSql = xSql & "     , M_取引先.企業名称 + M_取引先.店舗名称 + 'より'"
    xSql = xSql & "     , IsNull(M_未回答.投稿番号, '0')"
    xSql = xSql & "     , MP_掲示板新規.ﾀｲﾄﾙ"
    xSql = xSql & "     , MP_掲示板新規.内容"
    xSql = xSql & "     , MP_掲示板新規.ﾒｰﾙｱﾄﾞﾚｽ"
    xSql = xSql & "  FROM (SELECT *"
    xSql = xSql & "          FROM MP_掲示板新規 WITH (NOLOCK)"
    xSql = xSql & "         WHERE 掲示板種類 = 9"
    xSql = xSql & "           AND 掲載期間開始日 <= '" & apstrNews_SysDate & "'"  '現在掲載中のもの
    xSql = xSql & "           AND 掲載期間終了日 >= '" & apstrNews_SysDate & "'"
    xSql = xSql & "       ) MP_掲示板新規"
    '                     自分に投稿されたもの
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       (SELECT *"
    xSql = xSql & "          FROM M_掲示板投稿先 WITH (NOLOCK)"
    xSql = xSql & "         WHERE 投稿先企業区分 = " & xKigyoKbn
    xSql = xSql & "           AND (投稿先企業CD = " & Session("ComCd") & " OR 投稿先企業CD = 999999999)"
    xSql = xSql & "           AND (投稿先店舗CD = " & Session("BrcCd") & " OR 投稿先店舗CD = 99999) "
    xSql = xSql & "       ) M_掲示板投稿先"
    xSql = xSql & "    ON MP_掲示板新規.投稿番号 = M_掲示板投稿先.投稿番号"
    '                     取引があるものに絞込み
    xSql = xSql & " INNER JOIN"
    xSql = xSql & "       ("
    Select Case Trim(session("ComType"))
    '【仕入先ログイン時】
    Case CON_SIIRE        
        If vTaisyoFlg = 1 Then  '1回目→企業からの掲示板
            xSql = xSql & cfGetSqlInlineTable_RelationalClient(Session("ComType"),Session("ComCd"),Session("BrcCd"),1,3) 
        Else                    '2回目→メーカーからの掲示板 
            xSql = xSql & cfGetSqlInlineTable_RelationalClient(Session("ComType"),Session("ComCd"),Session("BrcCd"),1,6) 
        End If
    '【企業（本部）ログイン時】
    Case CON_HONBU,CON_SV 
        If vTaisyoFlg = 1 Then  '1回目→仕入先からの掲示板
            xSql = xSql & cfGetSqlInlineTable_RelationalClient(Session("ComType"),Session("ComCd"),Session("BrcCd"),1,2) 
        Else                    '2回目→FC企業からの掲示板 
            xSql = xSql & cfGetSqlInlineTable_RelationalClient(Session("ComType"),Session("ComCd"),Session("BrcCd"),1,3)
        End If 
    '【企業（店舗）ログイン時】
    Case CON_TENPO      
        xSql = xSql & cfGetSqlInlineTable_RelationalClient(Session("ComType"),Session("ComCd"),Session("BrcCd"),1,0)
    '【メーカーログイン時】
    Case CON_MAKERKBN     
        xSql = xSql & cfGetSqlInlineTable_RelationalClient(Session("ComType"),Session("ComCd"),Session("BrcCd"),1,0)    
    End Select
    
    xSql = xSql & "       ) M_取引先"
    xSql = xSql & "    ON MP_掲示板新規.企業区分 = M_取引先.企業区分"
    xSql = xSql & "   AND MP_掲示板新規.企業CD = M_取引先.企業CD"
    xSql = xSql & "   AND MP_掲示板新規.店舗CD = M_取引先.店舗CD"
    '                     未回答判定用クエリ
    xSql = xSql & "  LEFT JOIN"
    xSql = xSql & "       ("
    '                      新規投稿の未回答
    xSql = xSql & "        SELECT M_掲示板ｽﾃｰﾀｽ.投稿番号"
    xSql = xSql & "          FROM M_掲示板ｽﾃｰﾀｽ WITH (NOLOCK)"
    xSql = xSql & "          LEFT JOIN"
    xSql = xSql & "               MP_掲示板新規 WITH (NOLOCK)"
    xSql = xSql & "            ON M_掲示板ｽﾃｰﾀｽ.投稿番号 = MP_掲示板新規.投稿番号"
    xSql = xSql & "         WHERE MP_掲示板新規.要回答ﾌﾗｸﾞ=1"
    xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.連番=0"
    xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.回答ﾌﾗｸﾞ=0"
    xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.投稿先企業区分=" & xKigyoKbn
    xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.投稿先企業CD=" & Session("ComCd")
    xSql = xSql & "           AND M_掲示板ｽﾃｰﾀｽ.投稿先店舗CD=" & Session("BrcCd") 
    xSql = xSql & "           AND (isnull(回答期限日,'')='' or 回答期限日>= '" & apstrNews_SysDate & "')"
    xSql = xSql & "         UNION ALL "
    '                      回答の未回答
    xSql = xSql & "        SELECT MP_掲示板回答.投稿番号"
    xSql = xSql & "          FROM MP_掲示板回答 WITH (NOLOCK)"
    xSql = xSql & "          LEFT JOIN"
    xSql = xSql & "               MP_掲示板新規 WITH (NOLOCK)"
    xSql = xSql & "            ON MP_掲示板回答.投稿番号 = MP_掲示板新規.投稿番号"
    xSql = xSql & "         WHERE MP_掲示板回答.回答先企業区分=" & xKigyoKbn
    xSql = xSql & "           AND MP_掲示板回答.回答先企業CD=" & Session("ComCd")
    xSql = xSql & "           AND MP_掲示板回答.回答先店舗CD=" & Session("BrcCd") 
    xSql = xSql & "           AND MP_掲示板回答.要回答ﾌﾗｸﾞ=1"
    xSql = xSql & "           AND MP_掲示板回答.回答ﾌﾗｸﾞ=0"
    xSql = xSql & "           AND (ISNULL(回答期限日,'')='' OR 回答期限日>= '" & apstrNews_SysDate & "')"
    xSql = xSql & "       ) M_未回答"
    xSql = xSql & "    ON MP_掲示板新規.投稿番号 = M_未回答.投稿番号"
    xSql = xSql & " ORDER BY"
    xSql = xSql & "       MP_掲示板新規.掲載期間開始日 DESC"
    xSql = xSql & "     , MP_掲示板新規.更新日付 DESC"
    
    'SQL実行
    If vTaisyoFlg = 1 Then
        Select Case cfMkArraySearchData(xSql,apintNews_BBSReceive1Cnt,aparrNews_BBSReceive1Data,False)
        Case SQL_NG
            Call csOutputLogTxt(err.number, "afNews_GetBBSReceive(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
            Call asTopErrorHTML(99)
            Exit Function
        Case SQL_DATA_NONE
        Case SQL_SUCCESS
            For xIdx = 0 To apintNews_BBSReceive1Cnt - 1
                If apstrNews_BBSReceive1AllCd = "" Then
                    apstrNews_BBSReceive1AllCd = aparrNews_BBSReceive1Data(0,xIdx)
                Else
                    apstrNews_BBSReceive1AllCd = apstrNews_BBSReceive1AllCd & "," & aparrNews_BBSReceive1Data(0,xIdx)
                End If
            Next
        End Select
    Else
        Select Case cfMkArraySearchData(xSql,apintNews_BBSReceive2Cnt,aparrNews_BBSReceive2Data,False)
        Case SQL_NG
            Call csOutputLogTxt(err.number, "afNews_GetBBSReceive(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
            Call asTopErrorHTML(99)
            Exit Function
        Case SQL_DATA_NONE
        Case SQL_SUCCESS
            For xIdx = 0 To apintNews_BBSReceive2Cnt - 1
                If apstrNews_BBSReceive2AllCd = "" Then
                    apstrNews_BBSReceive2AllCd = aparrNews_BBSReceive2Data(0,xIdx)
                Else
                    apstrNews_BBSReceive2AllCd = apstrNews_BBSReceive2AllCd & "," & aparrNews_BBSReceive2Data(0,xIdx)
                End If
            Next
        End Select
    End If
    
    '正常終了
    afNews_GetBBSReceive = True
    
End Function



Function afNews_GetIntra(byval vTaisyoFlg)
'************************************************************************
'*  関数名      : Function afNews_GetIntra()
'*  機能概要    : 社内情報交換情報を取得
'*  引数        : ByVal vTaisyoFlg : ？？？？(IN)
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'************************************************************************
Dim xIdx
Dim xSql
Dim xCnt
Dim xTemp()
Dim xKigyoKbn
    
    afNews_GetIntra = False
    
    Select Case Trim(Session("ComType")) 
    Case CON_TENPO,CON_SV   '店舗、SVRは企業本部とする
        xKigyoKbn=CON_HONBU
    Case else
        xKigyoKbn=Session("ComType") 
    End Select 
    
    
    'SQL作成
    xSql = ""
    If apintNews_IntraDisplayCount <> 0 then
        xSql = xSql & "SELECT TOP " & apintNews_IntraDisplayCount & " * "
    Else
        xSql = xSql & "SELECT *"
    End If
    xSql = xSql & "  FROM ("
    '                      ★★★ 自投稿 ★★★
    xSql = xSql & "        SELECT MP_掲示板新規.投稿番号"
    xSql = xSql & "             , MP_掲示板新規.重要ﾌﾗｸﾞ"
    xSql = xSql & "             , MP_掲示板新規.更新日付"
    xSql = xSql & "             , MP_掲示板新規.添付ﾌﾗｸﾞ"
    xSql = xSql & "             , MP_掲示板新規.掲載期間開始日"
    xSql = xSql & "             , M_投稿先名称.投稿先名称"
    xSql = xSql & "             , IsNull(M_回答待ち.投稿番号,'0') As ｱｲｺﾝ判定"
    xSql = xSql & "             , MP_掲示板新規.ﾀｲﾄﾙ"
    xSql = xSql & "             , MP_掲示板新規.内容"
    xSql = xSql & "             , '' ﾒｰﾙｱﾄﾞﾚｽ"
    xSql = xSql & "             , 1 自投稿ﾌﾗｸﾞ"
    xSql = xSql & "          FROM (SELECT *"
    xSql = xSql & "                  FROM MP_掲示板新規 WITH (NOLOCK)"
    xSql = xSql & "                 WHERE 掲示板種類      = 99"
    xSql = xSql & "                   AND 企業区分        = " & xKigyoKbn
    xSql = xSql & "                   AND 企業CD          = " & Session("ComCd")
    xSql = xSql & "                   AND 店舗CD          = " & Session("BrcCd") 
    xSql = xSql & "                   AND 掲載期間開始日 <= '" & apstrNews_SysDate & "' "  '現在掲載中のもの
    xSql = xSql & "                   AND 掲載期間終了日 >= '" & apstrNews_SysDate & "'"
    xSql = xSql & "               ) MP_掲示板新規"
    '                             回答待ち判定用クエリ
    xSql = xSql & "          LEFT JOIN"
    xSql = xSql & "               (SELECT M_掲示板ｽﾃｰﾀｽ.投稿番号"
    xSql = xSql & "                  FROM M_掲示板ｽﾃｰﾀｽ WITH (NOLOCK)"
    xSql = xSql & "                  LEFT JOIN"
    xSql = xSql & "                       MP_掲示板新規 WITH (NOLOCK)"
    xSql = xSql & "                    ON M_掲示板ｽﾃｰﾀｽ.投稿番号 = MP_掲示板新規.投稿番号"
    xSql = xSql & "                 WHERE MP_掲示板新規.要回答ﾌﾗｸﾞ = 1"
    xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.連番 = 0"
    xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.回答ﾌﾗｸﾞ = 0"
    xSql = xSql & "                   AND (   IsNull(回答期限日,'') = ''"
    xSql = xSql & "                        OR 回答期限日 >= '" & apstrNews_SysDate & "'"
    xSql = xSql & "                       )"
    xSql = xSql & "                 UNION "   '回答の回答待ち
    xSql = xSql & "                SELECT MP_掲示板回答.投稿番号"
    xSql = xSql & "                  FROM MP_掲示板回答 WITH (NOLOCK)"
    xSql = xSql & "                  LEFT JOIN"
    xSql = xSql & "                       MP_掲示板新規 WITH (NOLOCK)"
    xSql = xSql & "                    ON MP_掲示板回答.投稿番号 = MP_掲示板新規.投稿番号"
    xSql = xSql & "                 WHERE MP_掲示板回答.回答元企業区分 = " & xKigyoKbn
    xSql = xSql & "                   AND MP_掲示板回答.回答元企業CD   = " & Session("ComCd")
    xSql = xSql & "                   AND MP_掲示板回答.回答元店舗CD   = " & Session("BrcCd") 
    xSql = xSql & "                   AND MP_掲示板回答.要回答ﾌﾗｸﾞ     = 1"
    xSql = xSql & "                   AND MP_掲示板回答.回答ﾌﾗｸﾞ       = 0"
    xSql = xSql & "                   AND (   IsNull(回答期限日,'') = ''"
    xSql = xSql & "                        OR 回答期限日 >= '" & apstrNews_SysDate & "'"
    xSql = xSql & "                       )"
    xSql = xSql & "               ) M_回答待ち"
    xSql = xSql & "            ON MP_掲示板新規.投稿番号 = M_回答待ち.投稿番号"
    '                             投稿先名取得用クエリ
    xSql = xSql & "          LEFT JOIN"
    xSql = xSql & "               ("
    Select Case trim(session("ComType"))
    '【仕入先ログイン時】
    Case CON_SIIRE
        xSql = xSql & "                SELECT WK_掲示板投稿先.投稿番号"
        xSql = xSql & "                     , CASE WHEN WK_掲示板投稿先.企業CD = 999999999"
        xSql = xSql & "                            THEN '全営業所'"
        xSql = xSql & "                            ELSE CASE WK_掲示板投稿先.店舗CD"
        xSql = xSql & "                                      WHEN 99999 THEN '全営業所'"
        xSql = xSql & "                                      WHEN 0 THEN M_仕入先.仕入先略称"
        xSql = xSql & "                                      ELSE M_仕入先営業所.営業所名称"
        xSql = xSql & "                                  END "
        xSql = xSql & "                        END + WK_掲示板投稿先.投稿先名称末尾 AS 投稿先名称"
        xSql = xSql & "                  FROM (SELECT 投稿番号"
        xSql = xSql & "                             , CASE WHEN COUNT(投稿番号) = 1"
        xSql = xSql & "                                    THEN ' へ'"
        xSql = xSql & "                                    ELSE ' （他）へ'"
        xSql = xSql & "                                END 投稿先名称末尾"
        xSql = xSql & "                             , MIN(投稿先企業CD) AS 企業CD"
        xSql = xSql & "                             , MIN(投稿先店舗CD) AS 店舗CD"
        xSql = xSql & "                          FROM M_掲示板投稿先 WITH (NOLOCK)"
        xSql = xSql & "                         WHERE 投稿先企業区分= 2"
        xSql = xSql & "                         GROUP BY"
        xSql = xSql & "                               投稿番号"
        xSql = xSql & "                       ) WK_掲示板投稿先"
        xSql = xSql & "                  LEFT JOIN"
        xSql = xSql & "                       M_仕入先 WITH (NOLOCK)"
        xSql = xSql & "                    ON WK_掲示板投稿先.企業CD = M_仕入先.仕入先CD"
        xSql = xSql & "                  LEFT JOIN"
        xSql = xSql & "                       M_仕入先営業所 WITH (NOLOCK)"
        xSql = xSql & "                    ON M_仕入先.仕入先CD = M_仕入先営業所.仕入先CD"
        xSql = xSql & "                   AND WK_掲示板投稿先.店舗CD = M_仕入先営業所.営業所CD"
    '【企業（本部・店舗）ログイン時】
    Case CON_HONBU,CON_SV,CON_TENPO
        xSql = xSql & "                SELECT WK_掲示板投稿先.投稿番号"
        xSql = xSql & "                     , CASE WHEN WK_掲示板投稿先.企業CD = 999999999"
        xSql = xSql & "                            THEN '全店舗'"
        xSql = xSql & "                            ELSE CASE WHEN WK_掲示板投稿先.店舗CD = 99999"
        xSql = xSql & "                                      THEN M_企業.企業略称 +'（全店舗）'"
        xSql = xSql & "                                      ELSE M_店舗.店舗名称"
        xSql = xSql & "                                  END "
        xSql = xSql & "                        END + WK_掲示板投稿先.投稿先名称末尾 AS 投稿先名称"
        xSql = xSql & "                  FROM (SELECT 投稿番号"
        xSql = xSql & "                             , CASE WHEN COUNT(投稿番号) = 1"
        xSql = xSql & "                                    THEN ' へ'"
        xSql = xSql & "                                    ELSE ' （他）へ'"
        xSql = xSql & "                                END 投稿先名称末尾"
        xSql = xSql & "                             , MIN(投稿先企業CD) AS 企業CD"
        xSql = xSql & "                             , MIN(投稿先店舗CD) AS 店舗CD"
        xSql = xSql & "                          FROM M_掲示板投稿先 WITH (NOLOCK)"
        xSql = xSql & "                         WHERE 投稿先企業区分= 3"
        xSql = xSql & "                         GROUP BY"
        xSql = xSql & "                               投稿番号"
        xSql = xSql & "                       ) WK_掲示板投稿先"
        xSql = xSql & "                  LEFT JOIN"
        xSql = xSql & "                       M_企業 WITH (NOLOCK)"
        xSql = xSql & "                    ON WK_掲示板投稿先.企業CD = M_企業.企業CD"
        xSql = xSql & "                  LEFT JOIN"
        xSql = xSql & "                       M_店舗 WITH (NOLOCK)"
        xSql = xSql & "                    ON M_企業.企業CD = M_店舗.企業CD"
        xSql = xSql & "                   AND WK_掲示板投稿先.店舗CD = M_店舗.店舗CD"
    End Select
    xSql = xSql & "               ) M_投稿先名称"
    xSql = xSql & "            ON MP_掲示板新規.投稿番号 = M_投稿先名称.投稿番号"   
    xSql = xSql & "         UNION "
    '                      ★★★ 投稿されたもの ★★★
    xSql = xSql & "        SELECT MP_掲示板新規.投稿番号"
    xSql = xSql & "             , MP_掲示板新規.重要ﾌﾗｸﾞ"
    xSql = xSql & "             , MP_掲示板新規.更新日付"
    xSql = xSql & "             , MP_掲示板新規.添付ﾌﾗｸﾞ"
    xSql = xSql & "             , MP_掲示板新規.掲載期間開始日"
    xSql = xSql & "             , CASE WHEN M_取引先.企業区分 = " & xKigyoKbn & " AND M_取引先.企業CD=" & Session("ComCd") & " AND M_取引先.店舗名称 <> '' "
    xSql = xSql & "                    THEN M_取引先.店舗名称" 
    xSql = xSql & "                    ELSE M_取引先.企業名称 + 店舗名称 "
    xSql = xSql & "                END + 'より'"
    xSql = xSql & "             , IsNull(M_未回答.投稿番号,'0') AS ｱｲｺﾝ判定"
    xSql = xSql & "             , MP_掲示板新規.ﾀｲﾄﾙ"
    xSql = xSql & "             , MP_掲示板新規.内容"
    xSql = xSql & "             , MP_掲示板新規.ﾒｰﾙｱﾄﾞﾚｽ"
    xSql = xSql & "             , 0 自投稿ﾌﾗｸﾞ"
    xSql = xSql & "          FROM (SELECT *"
    xSql = xSql & "                  FROM MP_掲示板新規 WITH (NOLOCK)"
    xSql = xSql & "                 WHERE 掲示板種類 = 99"
    xSql = xSql & "                   AND 掲載期間開始日 <= '" & apstrNews_SysDate & "'"  '現在掲載中のもの
    xSql = xSql & "                   AND 掲載期間終了日 >= '" & apstrNews_SysDate & "'"
    xSql = xSql & "               ) MP_掲示板新規"
    '                             自分に投稿されたもの
    xSql = xSql & "         INNER JOIN"
    xSql = xSql & "               (SELECT *"
    xSql = xSql & "                  FROM M_掲示板投稿先 WITH (NOLOCK)"
    xSql = xSql & "                 WHERE 投稿先企業区分 = " & xKigyoKbn
    xSql = xSql & "                   AND (投稿先企業CD = " & Session("ComCd") & " OR 投稿先企業CD = 999999999)"
    xSql = xSql & "                   AND (投稿先店舗CD = " & Session("BrcCd") & " OR 投稿先店舗CD = 99999) "
    xSql = xSql & "               ) M_掲示板投稿先"
    xSql = xSql & "            ON MP_掲示板新規.投稿番号 = M_掲示板投稿先.投稿番号"
    '                             取引があるものに絞込み
    xSql = xSql & "         INNER JOIN"
    xSql = xSql & "               (" & cfGetSqlInlineTable_RelationalClient(Session("ComType"), Session("ComCd"), Session("BrcCd"), 2, 0)
    xSql = xSql & "               ) M_取引先"
    xSql = xSql & "            ON MP_掲示板新規.企業区分=M_取引先.企業区分"
    xSql = xSql & "           AND MP_掲示板新規.企業CD=M_取引先.企業CD"
    xSql = xSql & "           AND MP_掲示板新規.店舗CD=M_取引先.店舗CD"
    '                             未回答判定用クエリ
    xSql = xSql & "          LEFT JOIN"
    xSql = xSql & "               ("
    '                              新規投稿の未回答
    xSql = xSql & "                SELECT M_掲示板ｽﾃｰﾀｽ.投稿番号"
    xSql = xSql & "                  FROM M_掲示板ｽﾃｰﾀｽ WITH (NOLOCK)"
    xSql = xSql & "                  LEFT JOIN"
    xSql = xSql & "                       MP_掲示板新規 WITH (NOLOCK)"
    xSql = xSql & "                    ON M_掲示板ｽﾃｰﾀｽ.投稿番号 = MP_掲示板新規.投稿番号"
    xSql = xSql & "                 WHERE MP_掲示板新規.要回答ﾌﾗｸﾞ = 1"
    xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.連番 = 0"
    xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.回答ﾌﾗｸﾞ = 0"
    xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.投稿先企業区分 = " & xKigyoKbn
    xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.投稿先企業CD = " & Session("ComCd")
    xSql = xSql & "                   AND M_掲示板ｽﾃｰﾀｽ.投稿先店舗CD = " & Session("BrcCd") 
    xSql = xSql & "                   AND (IsNull(回答期限日, '') = '' OR 回答期限日 >= '" & apstrNews_SysDate & "')"
    xSql = xSql & "                 UNION "
    '                              回答の未回答
    xSql = xSql & "                SELECT MP_掲示板回答.投稿番号"
    xSql = xSql & "                  FROM MP_掲示板回答 WITH (NOLOCK)"
    xSql = xSql & "                  LEFT JOIN"
    xSql = xSql & "                       MP_掲示板新規 WITH (NOLOCK)"
    xSql = xSql & "                    ON MP_掲示板回答.投稿番号 = MP_掲示板新規.投稿番号"
    xSql = xSql & "                 WHERE MP_掲示板回答.回答先企業区分 = " & xKigyoKbn
    xSql = xSql & "                   AND MP_掲示板回答.回答先企業CD = " & Session("ComCd")
    xSql = xSql & "                   AND MP_掲示板回答.回答先店舗CD = " & Session("BrcCd") 
    xSql = xSql & "                   AND MP_掲示板回答.要回答ﾌﾗｸﾞ = 1"
    xSql = xSql & "                   AND MP_掲示板回答.回答ﾌﾗｸﾞ = 0"
    xSql = xSql & "                   AND (IsNull(回答期限日,'') = '' OR 回答期限日 >= '" & apstrNews_SysDate & "')"
    xSql = xSql & "               ) M_未回答"
    xSql = xSql & "            ON MP_掲示板新規.投稿番号 = M_未回答.投稿番号"
    xSql = xSql & "       ) M_INTRA"
    xSql = xSql & " ORDER BY"
    xSql = xSql & "       M_INTRA.掲載期間開始日 DESC"
    xSql = xSql & "     , M_INTRA.更新日付 DESC"
    
    'SQL実行
    Select Case cfMkArraySearchData(xSql,apintNews_IntraCnt,aparrNews_IntraData,False)
    Case SQL_NG
        Call csOutputLogTxt(err.number, "afNews_GetIntra(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
        Call asTopErrorHTML(99)
        Exit Function
    Case SQL_DATA_NONE
    Case SQL_SUCCESS
        For xIdx = 0 To apintNews_IntraCnt - 1
            If apstrNews_IntraAllCd = "" Then
                apstrNews_IntraAllCd = aparrNews_IntraData(0,xIdx)
            Else
                apstrNews_IntraAllCd = apstrNews_IntraAllCd & "," & aparrNews_IntraData(0,xIdx)
            End if
        next
    End Select
    
    '正常終了
    afNews_GetIntra = True
    
End Function



Function afCheckNewOrder()
'************************************************************************
'*  関数名      : Function afCheckNewOrder()
'*  機能概要    : 新受発注移行判定
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        : 
'*  更新履歴    : Rev 14.4.22  新規作成 by 樋野
'************************************************************************
Dim xSql
Dim xRet
    
    afCheckNewOrder = False     '戻値初期化
    
    'M_発注ｺﾝﾄﾛｰﾙを参照し新受発注に移行しているか判定
    xSql = "SELECT 企業CD " 
    xSql = xSql & " FROM M_発注ｺﾝﾄﾛｰﾙ " 
    xSql = xSql & " WHERE 企業CD = " & Session("ComCd") 
    
    Select Case cfGetSearchData(xSql,xRet,false)
    Case SQL_NG
        'ｴﾗｰ
        call asTopErrorHTML(99)
        exit function
    Case SQL_DATA_NONE
        '検索ﾃﾞｰﾀ無し
        '新受発注に移行していない
        apintIkoCompFlg = 0
    Case SQL_SUCCESS
        '新受発注に移行済み
        apintIkoCompFlg = 1
    End Select
    
    afCheckNewOrder = True      '戻値設定
    
End Function



Function afNews_SetMisyoriData()
'************************************************************************
'*  関数名      : Function afNews_SetMisyoriData()
'*  機能概要    : 未処理ﾃﾞｰﾀの取得およびｾｯﾄ
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 10.12.10 新規作成 by 神田
'*              : Rev 11.1.26  iOS対応 by 神田
'************************************************************************
Dim xSql
Dim xTemp()
Dim xCnt
Dim xIdx
Dim xCol
Dim xRow
Dim xPgFlg	'ﾒﾆｭｰ存在ﾌﾗｸﾞ
    
    afNews_SetMisyoriData = False       '戻値初期化
    
    '**** ﾕｰｻﾞが各ﾒﾆｭｰを使用可能かﾁｪｯｸ ********************
    xPgFlg = ""
    xRow = 0
    For xIdx = 0 To Ubound(apstrNews_PgId,1)
        xSql = ""
        xSql = xSql & " SELECT M_ﾒﾆｭｰ定義.ﾒﾆｭｰID,M_ﾒﾆｭｰ定義.LinkURL,ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰID "
        xSql = xSql & " FROM M_ﾒﾆｭｰ定義 WITH (NOLOCK)"
        xSql = xSql & " WHERE ﾒﾆｭｰID IN ( "
        xSql = xSql &               " SELECT ﾒﾆｭｰ番号"
        xSql = xSql &               " FROM M_ﾒﾆｭｰ管理 WITH (NOLOCK)"
        xSql = xSql &               " WHERE 企業CD = " & Session("ComCd")
        xSql = xSql &               " AND ユーザID = '" & Session("LogonID") & "'"
        xSql = xSql &               " AND LinkURL LIKE '%" & apstrNews_PgId(xIdx,0) & "%' ) "
        xSql = xSql & " AND ﾒﾆｭｰID NOT IN ( "
        xSql = xSql &               " SELECT ﾒﾆｭｰID"
        xSql = xSql &               " FROM M_未使用PGﾒﾆｭｰ WITH (NOLOCK)"
        xSql = xSql &               " WHERE 企業CD = " & Session("ComCd")
        xSql = xSql &               " AND ユーザID = '" & Session("LogonID") & "'"
        xSql = xSql &               " AND GPID = " & Session("ComType")
'       xSql = xSql &               " AND 表示ﾌﾗｸﾞ = 0"
        xSql = xSql &               " AND LinkURL LIKE '%" & apstrNews_PgId(xIdx,0) & "%' )"
        xSql = xSql & " AND GPID = " & Session("ComType")
        xSql = xSql & " ORDER BY M_ﾒﾆｭｰ定義.ﾒﾆｭｰID"
        
        Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
        Case SQL_NG
            Call csOutputLogTxt(err.number, "afNews_SetMisyoriData(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
            Exit Function
        Case SQL_DATA_NONE
        Case SQL_SUCCESS
            '未処理ﾃﾞｰﾀ表示
            Redim Preserve apstrNews_MenuData(P_CON_NEWS_TABLET,xRow)
            apstrNews_MenuData(P_CON_NEWS_PGID,xRow) = apstrNews_PgId(xIdx,2)
            apstrNews_MenuData(P_CON_NEWS_TITLE,xRow) = apstrNews_PgId(xIdx,1)
            apstrNews_MenuData(P_CON_NEWS_MENUID,xRow) = xTemp(0,0)
            apstrNews_MenuData(P_CON_NEWS_LINK,xRow) = Replace(xTemp(1,0),"../","")
            apstrNews_MenuData(P_CON_NEWS_TABLET,xRow) = Cint(Trim(xTemp(2,0)))
            xPgFlg = 1
            xRow = xRow + 1
        End Select
    Next
    
    '全ﾌﾟﾛｸﾞﾗﾑが使えない時は、未処理ﾃﾞｰﾀ表示対象外
    If xPgFlg = "" Then
        '未処理ﾃﾞｰﾀ表示対象外
        apintNews_MishoriFlg = 0
        afNews_SetMisyoriData = True        '戻値設定
        Exit Function
    Else
        'ﾃﾞｰﾀのみ表示対象外
        apintNews_MishoriFlg = 1
    End If
    
    
    '**** 未処理ﾃﾞｰﾀ取得 **********************************
    xRow = 0
    xCol = 0
    For xIdx = 0 To Ubound(apstrNews_MenuData,2)
        xSql = ""
        If Trim(Session("ComType")) = CON_SIIRE Then
            '仕入ﾛｸﾞｲﾝ時
            xSql = xSql & " SELECT 処理日時,業者未処理件数"
            xSql = xSql & " FROM L_業者未処理ﾃﾞｰﾀ WITH (NOLOCK)"
            xSql = xSql & " WHERE 業者CD = " & Session("ComCd")
            xSql = xSql & " AND   営業所CD = " & Session("BrcCd")
            xSql = xSql & " AND   ProgramID LIKE '%" & apstrNews_MenuData(P_CON_NEWS_PGID,xIdx) & "%'"
        Else
            '企業ﾛｸﾞｲﾝ時
            xSql = xSql & " SELECT 処理日時,店舗未処理件数,企業未処理件数"
            xSql = xSql & " FROM L_企業未処理ﾃﾞｰﾀ WITH (NOLOCK)"
            xSql = xSql & " WHERE 企業CD = " & Session("ComCd")
            xSql = xSql & " AND   店舗CD = " & Session("BrcCd")
            xSql = xSql & " AND   ProgramID LIKE '%" & apstrNews_MenuData(P_CON_NEWS_PGID,xIdx) & "%'"
            If Trim(Session("ComType")) = CON_HONBU Then
                xSql = xSql & " AND   (店舗未処理件数 > 0 OR 企業未処理件数 > 0)"
            Else
                xSql = xSql & " AND   店舗未処理件数 > 0"
            End If
        End If
        
        Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
        Case SQL_NG
            Call csOutputLogTxt(err.number, "afNews_SetMisyoriData(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
            Exit Function
        Case SQL_DATA_NONE
        Case SQL_SUCCESS
            '未処理ﾃﾞｰﾀ表示
            Redim Preserve aparrNews_MishoriData(Ubound(xTemp,1)+Ubound(apstrNews_MenuData,1) + 1,xRow)
            aparrNews_MishoriData(P_CON_NEWS_PGID,xRow)   = apstrNews_MenuData(P_CON_NEWS_PGID,xIdx)
            aparrNews_MishoriData(P_CON_NEWS_TITLE,xRow)  = apstrNews_MenuData(P_CON_NEWS_TITLE,xIdx)
            aparrNews_MishoriData(P_CON_NEWS_MENUID,xRow) = apstrNews_MenuData(P_CON_NEWS_MENUID,xIdx)
            aparrNews_MishoriData(P_CON_NEWS_LINK,xRow)   = apstrNews_MenuData(P_CON_NEWS_LINK,xIdx)
            aparrNews_MishoriData(P_CON_NEWS_TABLET,xRow) = apstrNews_MenuData(P_CON_NEWS_TABLET,xIdx)
            For xCol = 0 To Ubound(xTemp,1)
                aparrNews_MishoriData(xCol + P_CON_NEWS_TABLET + 1,xRow) = xTemp(xCol,0)
            Next
            xRow = xRow + 1
            '全ﾃﾞｰﾀ表示
            apintNews_MishoriFlg = 2
        End Select
    Next
    
    afNews_SetMisyoriData = True
    
End Function



Function afNews_SetKintaiErrorData()
'************************************************************************
'*  関数名      : Function afNews_SetKintaiErrorData()
'*  機能概要    : 未処理ﾃﾞｰﾀの取得およびｾｯﾄ
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 12.9.26  勤怠・応援エラー件数表示対応 by 酒匂
'************************************************************************
Dim xSql
Dim xTemp()
Dim xCnt
Dim xIdx
Dim xCol
Dim xRow
Const P_CON_NEWS_PGID   = 0     'ﾌﾟﾛｸﾞﾗﾑID
Const P_CON_NEWS_TITLE  = 1     '表示ﾀｲﾄﾙ
Const P_CON_NEWS_MENUID = 2     'ﾒﾆｭｰID
Const P_CON_NEWS_LINK   = 3     'LinkURL
Const P_CON_NEWS_TABLET = 4     'ﾀﾌﾞﾚｯﾄｻﾌﾞﾒﾆｭｰID
Const P_CON_NEWS_DATE   = 5     '処理日時
Const P_CON_NEWS_COUNT  = 6     '店舗件数
Const P_CON_NEWS_ALLCNT = 7     '全企業件数
    
    
    
    afNews_SetKintaiErrorData = False       '戻値初期化
    
    '**** ﾕｰｻﾞがエラー表示対象かﾁｪｯｸ ********************
    xSql = ""
    xSql = xSql & " SELECT 企業CD "
    xSql = xSql & "   FROM M_環境設定_勤怠_基本設定 WITH (NOLOCK)"
    xSql = xSql & "  WHERE 企業CD = " & Session("ComCd")
    xSql = xSql & "    AND 勤怠応援ｴﾗｰ表示ﾌﾗｸﾞ= 1 "
    
    Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
    Case SQL_NG
        Call csOutputLogTxt(err.number, "afNews_SetKintaiErrorData(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
        Exit Function
    Case SQL_DATA_NONE
        apintNews_KintaiErrorFlg = 0   '勤怠・応援ｴﾗｰ　表示対象外
        afNews_SetKintaiErrorData = True
        Exit Function
    Case SQL_SUCCESS
        apintNews_KintaiErrorFlg = 1   '勤怠・応援ｴﾗｰ　表示対象
    End Select
    
    xRow= -1
    
    '**** 勤怠・応援ｴﾗｰﾃﾞｰﾀ取得 **********************************  
    '①店舗ｴﾗｰ件数
    xSql = "SELECT "
    xSql = xSql & " MAX(処理日時) AS 処理日時"
    xSql = xSql & ",SUM(勤怠ｴﾗｰ件数 + 勤怠応援者ｴﾗｰ件数) AS 勤怠ｴﾗｰ件数"
    xSql = xSql & ",SUM(応援元ｴﾗｰ件数 + 応援先ｴﾗｰ件数) AS 応援ｴﾗｰ件数"
    xSql = xSql & " FROM L_企業ｴﾗｰﾃﾞｰﾀ WITH (NOLOCK)"
    xSql = xSql & " GROUP BY 企業CD,店舗CD"
    xSql = xSql & " HAVING 企業CD  = " & Session("ComCd")
    xSql = xSql & "   AND  店舗CD  = " & Session("BrcCd")
    xSql = xSql & "   AND (ISNULL(SUM(勤怠ｴﾗｰ件数 + 勤怠応援者ｴﾗｰ件数),0)> 0 "
    xSql = xSql & "       OR ISNULL(SUM(応援元ｴﾗｰ件数 + 応援先ｴﾗｰ件数),0)> 0 )"
    Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
    Case SQL_NG
        Call csOutputLogTxt(err.number, "afNews_SetKintaiErrorData(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
        Exit Function
    Case SQL_DATA_NONE
    Case SQL_SUCCESS
        
        Redim aparrNews_KintaiErrorData(7,1)
        
        aparrNews_KintaiErrorData(P_CON_NEWS_TITLE,0) = "勤怠エラーデータ"
        aparrNews_KintaiErrorData(P_CON_NEWS_LINK,0)  = "tbf000"
        aparrNews_KintaiErrorData(P_CON_NEWS_DATE,0)  = xTemp(0,0)
        aparrNews_KintaiErrorData(P_CON_NEWS_COUNT,0) = xTemp(1,0)
        
        aparrNews_KintaiErrorData(P_CON_NEWS_TITLE,1) = "応援エラーデータ"
        aparrNews_KintaiErrorData(P_CON_NEWS_LINK,1)  = ""
        aparrNews_KintaiErrorData(P_CON_NEWS_DATE,1)  = xTemp(0,0)
        aparrNews_KintaiErrorData(P_CON_NEWS_COUNT,1) = xTemp(2,0)
        
    End Select
    
    If Trim(Session("ComType")) = CON_HONBU Then
        '本部ﾛｸﾞｲﾝ時
        '②本部ｴﾗｰ件数
        xSql = "SELECT "
        xSql = xSql & " MAX(処理日時) AS 処理日時"
        xSql = xSql & ",SUM(勤怠ｴﾗｰ件数 + 勤怠応援者ｴﾗｰ件数) AS 勤怠ｴﾗｰ件数"
        xSql = xSql & ",SUM(応援元ｴﾗｰ件数 + 応援先ｴﾗｰ件数) AS 応援ｴﾗｰ件数"
        xSql = xSql & " FROM L_企業ｴﾗｰﾃﾞｰﾀ WITH (NOLOCK)"
        xSql = xSql & " GROUP BY 企業CD"
        xSql = xSql & " HAVING 企業CD  = " & Session("ComCd")
        xSql = xSql & "   AND (ISNULL(SUM(勤怠ｴﾗｰ件数 + 勤怠応援者ｴﾗｰ件数),0)> 0 "
        xSql = xSql & "       OR ISNULL(SUM(応援元ｴﾗｰ件数 + 応援先ｴﾗｰ件数),0)> 0 )"
        
        Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
        Case SQL_NG
            Call csOutputLogTxt(err.number, "afNews_SetKintaiErrorData(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
            Exit Function
        Case SQL_DATA_NONE
        Case SQL_SUCCESS
            
            If cfArrayCount(aparrNews_KintaiErrorData,2) = 0 Then 
                '店舗ｴﾗｰ件数なし
                Redim aparrNews_KintaiErrorData(7,1)
                
                aparrNews_KintaiErrorData(P_CON_NEWS_TITLE,0)  = "勤怠エラーデータ"
                aparrNews_KintaiErrorData(P_CON_NEWS_LINK,0)   = "tbf000"
                aparrNews_KintaiErrorData(P_CON_NEWS_DATE,0)   = xTemp(0,0)
                aparrNews_KintaiErrorData(P_CON_NEWS_COUNT,0)  = "0"
                aparrNews_KintaiErrorData(P_CON_NEWS_ALLCNT,0) = xTemp(1,0)
                
                aparrNews_KintaiErrorData(P_CON_NEWS_TITLE,1)  = "応援エラーデータ"
                aparrNews_KintaiErrorData(P_CON_NEWS_LINK,1)   = "" 
                aparrNews_KintaiErrorData(P_CON_NEWS_DATE,1)   = xTemp(0,0)
                aparrNews_KintaiErrorData(P_CON_NEWS_COUNT,1)  = "0"
                aparrNews_KintaiErrorData(P_CON_NEWS_ALLCNT,1) = xTemp(2,0)
            Else
                '店舗ｴﾗｰ件数あり
                If aparrNews_KintaiErrorData(P_CON_NEWS_DATE,0) < xTemp(0,0) Then
                    aparrNews_KintaiErrorData(P_CON_NEWS_DATE,0) = xTemp(0,0)
                    aparrNews_KintaiErrorData(P_CON_NEWS_DATE,1) = xTemp(0,0)
                End If
                aparrNews_KintaiErrorData(P_CON_NEWS_ALLCNT,0) = xTemp(1,0)
                aparrNews_KintaiErrorData(P_CON_NEWS_ALLCNT,1) = xTemp(2,0)
            End If
        End Select
        
        '③FCｴﾗｰ件数
        xSql = "SELECT "
        xSql = xSql & " MAX(処理日時) AS 処理日時"
        xSql = xSql & ",SUM(勤怠ｴﾗｰ件数 + 勤怠応援者ｴﾗｰ件数) AS 勤怠ｴﾗｰ件数"
        xSql = xSql & ",SUM(応援元ｴﾗｰ件数 + 応援先ｴﾗｰ件数) AS 応援ｴﾗｰ件数"
        xSql = xSql & " FROM MT_店舗選択表示_See WITH (NOLOCK)"
        xSql = xSql & " LEFT JOIN L_企業ｴﾗｰﾃﾞｰﾀ WITH (NOLOCK)"
        xSql = xSql & "   ON  MT_店舗選択表示_See.表示企業CD = L_企業ｴﾗｰﾃﾞｰﾀ.企業CD"
        xSql = xSql & "   AND MT_店舗選択表示_See.表示店舗CD = L_企業ｴﾗｰﾃﾞｰﾀ.店舗CD"
        xSql = xSql & " GROUP BY ﾛｸﾞｵﾝ企業CD,表示切替日"
        xSql = xSql & " HAVING MT_店舗選択表示_See.ﾛｸﾞｵﾝ企業CD  = " & Session("ComCd")
        xSql = xSql & "   AND MT_店舗選択表示_See.表示切替日 >= '" & apstrNews_SysDate & "'"
        xSql = xSql & "   AND (ISNULL(SUM(勤怠ｴﾗｰ件数 + 勤怠応援者ｴﾗｰ件数),0)> 0 "
        xSql = xSql & "       OR ISNULL(SUM(応援元ｴﾗｰ件数 + 応援先ｴﾗｰ件数),0)> 0 )"
        
        Select Case cfMkArraySearchData(xSql,xCnt,xTemp,false)
        Case SQL_NG
            Call csOutputLogTxt(err.number, "afNews_SetKintaiErrorData(news.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
            Exit Function
        Case SQL_DATA_NONE
        Case SQL_SUCCESS
            
            xRow = cfArrayCount(aparrNews_KintaiErrorData,2) 
            
            Redim Preserve aparrNews_KintaiErrorData(7,xRow + 1)
            
            aparrNews_KintaiErrorData(P_CON_NEWS_TITLE,xRow) = "勤怠エラーデータ(FC)"
            aparrNews_KintaiErrorData(P_CON_NEWS_LINK,xRow)  = "tbf001"
            aparrNews_KintaiErrorData(P_CON_NEWS_DATE,xRow)  = xTemp(0,0)
            aparrNews_KintaiErrorData(P_CON_NEWS_COUNT,xRow) = xTemp(1,0)
            
            aparrNews_KintaiErrorData(P_CON_NEWS_TITLE,xRow + 1) = "応援エラーデータ(FC)"
            aparrNews_KintaiErrorData(P_CON_NEWS_LINK,xRow + 1)  = ""
            aparrNews_KintaiErrorData(P_CON_NEWS_DATE,xRow + 1)  = xTemp(0,0)
            aparrNews_KintaiErrorData(P_CON_NEWS_COUNT,xRow + 1) = xTemp(2,0)
        End Select
    End If
    
    
    afNews_SetKintaiErrorData = True        '戻値設定
    
End Function



sub asNews_EditHTML()
'************************************************************************
'*  関数名      : Sub asNews_EditHTML()
'*  機能概要    : 画面表示
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 7.8.31   新規作成  by 大庭
'*              : Rev 11.1.26  iOS対応 by 神田
'*              : Rev 11.5.18  連絡先未登録ﾒｯｾｰｼﾞ表示処理追加 by 池松
'*              : Rev 12.9.26  勤怠・応援エラー件数表示対応 by 酒匂
'************************************************************************
Dim xIdx        'ｶｳﾝﾀ
Dim xbtnWidth
Dim xbtnCol
Const xOshiraseTitleByte = 200
Const xOshiraseSubTitleByte = 50
Const xBBSTitleByte = 22
Const xBBSSubTitleByte = 38
    
    xbtnWidth = "150px"
    
    If Request("hidMenuId") <> "" Then
        '未処理画面遷移時は、onloadｲﾍﾞﾝﾄは無し
        apstrNews_OnloadEvent = ""
    End If
    
    'Rev 18.10.1  「掲示板」「社内情報交換」一覧を非表示に変更 Add ++
    apUsingBBS = False
    apUsingIntra = False
    'Rev 18.10.1  「掲示板」「社内情報交換」一覧を非表示に変更 Add --
    
'-----------------------------------------------------
' head部出力
'-----------------------------------------------------
If apstrNews_FrameFlag = "1" Then
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<% If Not cfEqDeviceType(G_CON_DEVICE_PC) Then 'ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末 %>
<link rel="StyleSheet" type="text/css" href="../portal/common/ss_portal_tablet.css">
<% Else 'PC端末 %>
<link rel="StyleSheet" type="text/css" href="<%=PORTAL_STYLESHEET%>">
<% End If %>
<base target="_parent">
<script src="../food/common/javascript/jquery.js"></script>
<style type="text/css">
<!-- 
a:link { color: #006666 ; } /* 通常時 */
a:visited { color: purple ; } /* 訪問済 */
a:active { color; orange ; } /* クリック時 */
a:hover { color: orange ; } /* オンマウス時 */

p a:link { color: dimgray ; } /* 通常時 */
p a:visited { color: dimgray ; } /* 訪問済 */
p a:active { color; orange ; } /* クリック時 */
p a:hover { color: orange ; } /* オンマウス時 */
p {color: dimgray ;}
-->
</style>
<script language="JavaScript">
<!--
    //ブラウザの戻るボタンを無効化
    history.forward();
//-->
</script>
<%
    Call asNews_Javascript()
%>
</head>
<body onload="<%=apstrNews_OnloadEvent%>" onunload="asjSubWinOsiraseClose();">
<%
End If

'-----------------------------------------------------
' メイン部出力
'-----------------------------------------------------
%>
<table width="100%" height="100%">
<tr height="10px">
	<td>
		<%
		'◆◆アプリケーションメニュー◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆
		If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
		'ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末
		%>

		<table width="97%">
		<tr>

		<%For xIdx=0 To Ubound(aparrNews_Title,2)
			'ﾎﾞﾀﾝ基本設定
			xbtnCol = 2
			xbtnWidth = "370px"
			%>
			<td style="padding-top:20px;">
				<%If Clng(aparrNews_Title(0,xIdx))<9000 then%>
				<input type="button" name="btnMenu<%=xIdx%>" value="<%=aparrNews_Title(1,xIdx)%>"
				style="width:<%=xbtnWidth%>; height:70px; font-size:20pt;border-width:2px;" onclick="asjNewsClickButton('<%=aparrNews_Title(2,xIdx)%>');return false;">
				<%Else%>
				<input type="button" name="btnMenu<%=xIdx%>" value="<%=aparrNews_Title(1,xIdx)%>" 
				style="width:<%=xbtnWidth%>; height:70px; font-size:20pt;border-width:2px;" onclick="window.open('<%=aparrNews_Title(2,xIdx)%>', '_blank');">
				<%End If%>				
			</td>
			<%If xIdx Mod xbtnCol = xbtnCol - 1 Then%>
		</tr>
		<tr>
			<%End If%>
		<%Next%>
		
		<%Do Until xIdx Mod xbtnCol = 0
		  '最終行の空部分調整%>
			<td></td>
		<%xIdx = xIdx +1%>
		<%Loop%>

		</tr>
		</table>
		<%
		Else
		'PC端末
		%>
		<table height="20px" width="100%" bgcolor="<%=P_CON_NEWS_TitleColor%>">
		<tr>
			<td>
		　		<b>アプリケーションメニュー</b>
			</td>
		</tr>
		</table>
		<table width="20px" align="left">
		<tr><td></td></tr>
		</table>
		<table width="97%">
		<%if apstrNews_ReturnUrl <> "" then  '個別ﾒﾆｭｰ時は固定で業務ﾒﾆｭｰ%>
		<tr>
			<td>
				<input type="button" name="btnMyMenu" value="業務メニュー" style="width:<%=xbtnWidth%>" onclick="asjNewsClickButton('../food/menu/default.asp');return false;">
			</td>
		</tr>	
		<%else%>	
		<%if apUsingMyMenu = true then%>
		<tr>
			<td colspan="4">
				<input type="button" name="btnMyMenu" value="マイメニュー" style="width:<%=xbtnWidth%>" onclick="asjNewsClickButton('../food/menu/default.asp?MenuID=MyMenu');return false;">
			</td>
		</tr>
		<%end if%>
		<tr>
		<%for xIdx=0 to ubound(aparrNews_Title,2)%>
			<td width="25%">
				<%if clng(aparrNews_Title(0,xIdx))<9000 then%>
				<input type="button" name="btnMenu<%=xIdx%>" value="<%=aparrNews_Title(1,xIdx)%>" style="width:<%=xbtnWidth%>" onclick="asjNewsClickButton('<%=aparrNews_Title(2,xIdx)%>');return false;">
				<%else%>
				<input type="button" name="btnMenu<%=xIdx%>" value="<%=aparrNews_Title(1,xIdx)%>" style="width:<%=xbtnWidth%>" onclick="window.open('<%=aparrNews_Title(2,xIdx)%>', '_blank');">
				<%end if%>				
			</td>
			<%if xIdx mod 4 = 3 then%>
		</tr>
		<tr>
			<%end if%>
		<%next%>
		<%Do until xIdx mod 4 = 0  '最終行の空部分調整%>
			<td width="25%"></td>
			<%xIdx = xIdx +1%>
		<%loop%>
		</tr>
		<%end if%>
		</table>
<%End If%>
	<br>
<%'◆◆未処理データ◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆%>
<%If apintNews_MishoriFlg > 0 Then%>
	<!-- ﾀｲﾄﾙ部 -->
	<table height="20px" width="100%" bgcolor="<%=P_CON_NEWS_TitleColor%>"><tr><td>
		　<b>未処理データ</b>
	</td></tr></table>
	<!-- ﾃﾞｰﾀ部 -->
	<%If apintNews_MishoriFlg = 2 Then%>
		<br>
		<table width="60%">
		<%For xIdx = 0 To Ubound(aparrNews_MishoriData,2)%>
			<tr><td nowrap width="20px"></td>
			<td nowrap width="150px" align="left">
			<%'If aparrNews_MishoriData(P_CON_NEWS_TABLET,xIdx) = 0 And (Cstr(Trim(Session("LogonDevice"))) = G_CON_IPAD Or Cstr(Trim(Session("LogonDevice"))) = G_CON_IPHONE) Then%>
			<%'↓iPad/iPhoneﾛｸﾞｵﾝ時はリンク無しに変更 2011/04/12%>
			<%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
			  'ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末%>
				<%=aparrNews_MishoriData(P_CON_NEWS_TITLE,xIdx)%>
			<%Else%>
				<a href="../food/<%=aparrNews_MishoriData(P_CON_NEWS_LINK,xIdx)%>" onclick="asSetToMenu('<%=aparrNews_MishoriData(P_CON_NEWS_MENUID,xIdx)%>');">
				<%=aparrNews_MishoriData(P_CON_NEWS_TITLE,xIdx)%></a>
			<%End If%>
			</td>
			<td nowrap width="170px" align="left">
				<%=aparrNews_MishoriData(P_CON_NEWS_DATE,xIdx)%> 時点
			</td>
			<%If Trim(Session("ComType")) = CON_HONBU And aparrNews_MishoriData(P_CON_NEWS_PGID,xIdx) = "gsf03" Then%>
				<td nowrap width="90px" align="left">本部  <%=aparrNews_MishoriData(P_CON_NEWS_COUNT,xIdx)%>（件）</td>
				<td nowrap width="90px" align="left">全社  <%=aparrNews_MishoriData(P_CON_NEWS_ALLCNT,xIdx)%>（件）</td>
				<!-- Rev 11.1.7 add -->
				<td nowrap width="*" align="left"><font color="darkblue">※業者未出荷件数も含みます。</font></td>
				</tr>
			<%ElseIf Trim(Session("ComType")) = CON_HONBU And aparrNews_MishoriData(P_CON_NEWS_PGID,xIdx) = "gmf42" Then%>
				<td nowrap width="90px" align="left">
					<%=aparrNews_MishoriData(P_CON_NEWS_ALLCNT,xIdx)%>（件）
				</td>
			<%Else%>
				<td nowrap width="90px" align="left">
					<%=aparrNews_MishoriData(P_CON_NEWS_COUNT,xIdx)%>（件）
				</td>
				<!-- Rev 11.1.7 add -->
				<% If Trim(Session("ComType")) <> CON_SIIRE Then %>
				<td nowrap width="*" align="left"><font color="darkblue">※業者未出荷件数も含みます。</font></td>
				<% End If %>
				</tr>
			<%End If%>
		<%Next%>
		</table>
		<form action="news.asp" method="POST" name="frmToMenu" target="_self" onsubmit="return false">
			<input type="hidden" name="hidMenuId">
			<input type="hidden" name="hidLinkURL">
		</form>
	<%Else%>
	<br>
	<%End If%>
<%End If%>
<%'◆◆勤怠応援エラーデータ◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆%>
<%If apintNews_KintaiErrorFlg > 0 Then%>
	<!-- ﾀｲﾄﾙ部 -->
	<table height="20px" width="100%" bgcolor="<%=P_CON_NEWS_TitleColor%>"><tr><td>
		　<b>エラーデータ</b>
	</td></tr></table>
	<!-- ﾃﾞｰﾀ部 -->
	<%If cfArrayCount(aparrNews_KintaiErrorData,2) > 0 Then%>
		<br>
		<table width="100%">
		<%For xIdx = 0 To Ubound(aparrNews_KintaiErrorData,2)%>
			<tr><td nowrap width="20px"></td>
			<td nowrap width="150px" align="left">
			<%If cfEqDeviceType(G_CON_DEVICE_SMARTPHONE) OR aparrNews_KintaiErrorData(P_CON_NEWS_LINK,xIdx) = "" Then
			  'ｽﾏｰﾄﾌｫﾝ端末はリンク無し%>
				<%=aparrNews_KintaiErrorData(P_CON_NEWS_TITLE,xIdx)%>
			<%Else%>
				<a href="../food/tb/<%=aparrNews_KintaiErrorData(P_CON_NEWS_LINK,xIdx)%>/default.asp?hidTopPortal=1&hidKigyoCd=<%=Session("ComCd")%>&hidSelTenpo=<%=Session("BrcCd")%>">
				<%=aparrNews_KintaiErrorData(P_CON_NEWS_TITLE,xIdx)%></a>
			<%End If%>
			</td>
			<td nowrap width="170px" align="left">
				<%=aparrNews_KintaiErrorData(P_CON_NEWS_DATE,xIdx)%> 時点
			</td>
			<%If Trim(Session("ComType")) = CON_HONBU And right(aparrNews_KintaiErrorData(P_CON_NEWS_TITLE,xIdx),4) <> "(FC)" Then%>
				<td nowrap width="90px" align="left">本部  <%=aparrNews_KintaiErrorData(P_CON_NEWS_COUNT,xIdx)%>（件）</td>
				<td nowrap width="90px" align="left">全社  <%=aparrNews_KintaiErrorData(P_CON_NEWS_ALLCNT,xIdx)%>（件）</td>
				</tr>
			<%Else%>
				<td nowrap width="90px" align="left"><%=aparrNews_KintaiErrorData(P_CON_NEWS_COUNT,xIdx)%>（件）</td>
				<td nowrap width="90px" align="left"></td>
				</tr>
			<%End If%>
		<%Next%>
		</table>
		<form action="news.asp" method="POST" name="frmToKintai" target="_self" onsubmit="return false">
			<input type="hidden" name="hidMenuId">
			<input type="hidden" name="hidLinkURL">
		</form>
	<%Else%>
	<br>
	<%End If%>
<%End If%>
<%'◆◆お知らせ◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆◆%>
	<table height="20px" width="100%" bgcolor="<%=P_CON_NEWS_TitleColor%>"><tr><td>
		　<b>お知らせ</b>
	</td></tr></table>
	<br>
	<%If (Trim(CStr(SESSION("ComType"))) <> CON_ASPIT) And (Trim(CStr(SESSION("ComType"))) <> CON_SV) Then%>	
	<table height="20px" width="60%"><tr><td width="20px"></td><td>
		<b><img src="../image/mark/arrow_redS.gif" WIDTH="14" HEIGHT="12">　未回答：<%=apintNews_IntMikaitoCnt%>件</b>
	</td><td>
		<b><img src="../image/mark/arrow_yellowS.gif" WIDTH="14" HEIGHT="12">　回答待ち：<%=apintNews_IntMachiCnt%>件</b>
	</td></tr></table>
	<%End If%>	
</td></tr>
<tr><td>
<%If cfEqDeviceType(G_CON_DEVICE_PC) Then%>
	<div id="Layer_List" style="position:relative; height:100%;width:98%; overflow-y:scroll;left: 15px;border:solid 1px gray;padding-left:5px">
<%Else%>
<!--iPad/iPhoneの場合はdiv制御を行わない-->
	<div id="Layer_List" style="position:relative; height:100%;width:98%; min-height:590px; left: 15px;border:solid 1px gray;padding-left:5px">
<%End If%>
<%'*********ASPITからのお知らせ**********%>

	<table height="30px" width="100%"><tr>
		<td width="20px"><img src="../image/mark/indexred.gif" WIDTH="10px" HEIGHT="15px"></td>
		<td><b>ASPITからのお知らせ</b></td></tr>
	</table>
	<table width="100%">
	<%for xIdx=0 to apintNews_OsiraseCnt-1%>
	<tr valign="top" height="22px">
		<td width="10px"></td>
		<td width="10px">
			<%if trim(aparrNews_OsiraseData(1,xIdx))="1" then%>
			<img src="../image/mark/caution.gif" WIDTH="5" HEIGHT="16">
			<%end if%>
		</td>
		<td width="30px">
			<%if FORMAT(aparrNews_OsiraseData(2,xIdx),"YYYY/MM/DD")>= FORMAT(dateadd("d",apintNews_NewDisplaySpan*-1,now),"YYYY/MM/DD") or _
			     FORMAT(aparrNews_OsiraseData(4,xIdx),"YYYY/MM/DD")>= FORMAT(dateadd("d",apintNews_NewDisplaySpan*-1,now),"YYYY/MM/DD") then%>
			<img src="../image/mark/new.gif" WIDTH="26" HEIGHT="11">
			<%end if%>
		</td>
		<td width="20px">
			<%if trim(aparrNews_OsiraseData(3,xIdx))<>"" then%>
			<img src="../image/mark/file.gif" WIDTH="12" HEIGHT="15">
			<%end if%>
		</td>
		<td width="65px"><%=FORMAT(aparrNews_OsiraseData(4,xIdx),"YYYY/MM/DD")%></td>
		<td width="400px">
			<a href="../inf/meisai.asp?hidToukouNo=<%=aparrNews_OsiraseData(0,xIdx)%>&hidDtlFlg=1">
			<%=afNews_ByteFormat(aparrNews_OsiraseData(5,xIdx),xOshiraseTitleByte)%>
			</a>
		</td>
		<td width>
			<%=afNews_ByteFormat(aparrNews_OsiraseData(6,xIdx),xOshiraseSubTitleByte)%>
		</td>
		</tr>
	<%next%>	
	</table>
<br>
	
<%'*********掲示板情報(自投稿)**********%>
<%If (Trim(CStr(SESSION("ComType"))) <> CON_ASPIT) And (Trim(CStr(SESSION("ComType"))) <> CON_SV) And apUsingBBS = True Then%>
	<table height="30px" width="100%"><tr>
		<td width="20px"><img src="../image/mark/indexred.gif" WIDTH="10px" HEIGHT="15px"></td>
		<td><b>新着メッセージ</b></td></tr>
	</table>
	<table height="25px" width="100%"><tr>
		<td width="5px"></td>
		<td bgcolor="<%=P_CON_NEWS_FieldColor%>">
		<p>　■
			<a href="javascript:void(0);" onclick="afjToBBSDefault('<%=apsreNews_BBSSendAllCd%>');return false;">
			  投稿メッセージ
			</a>
		</p>
		</td></tr>
	</table>
	<table width="100%">
	<%for xIdx=0 to apintNews_BBSSendCnt-1%>
	<tr valign="top" height="22px">
		<td width="10px"></td>
		<td width="10px">
			<%if trim(aparrNews_BBSSendData(1,xIdx))="1" then%>
			<img src="../image/mark/caution.gif" WIDTH="5" HEIGHT="16">
			<%end if%>
		</td>
		<td width="30px">
			<%if FORMAT(aparrNews_BBSSendData(2,xIdx),"YYYY/MM/DD")>= FORMAT(dateadd("d",apintNews_NewDisplaySpan*-1,now),"YYYY/MM/DD") or _
			     FORMAT(aparrNews_BBSSendData(4,xIdx),"YYYY/MM/DD")>= FORMAT(dateadd("d",apintNews_NewDisplaySpan*-1,now),"YYYY/MM/DD") then%>
			<img src="../image/mark/new.gif" WIDTH="26" HEIGHT="11">
			<%end if%>
		</td>
		<td width="20px">
			<%if trim(aparrNews_BBSSendData(3,xIdx))<>"0" then%>
			<img src="../image/mark/file.gif" WIDTH="12" HEIGHT="15">
			<%end if%>
		</td>
		<td width="65px"><%=FORMAT(aparrNews_BBSSendData(4,xIdx),"YYYY/MM/DD")%></td>
		<td width="145px">
			<%=aparrNews_BBSSendData(5,xIdx)%>
		</td>
		</td>
		<td width="15px">
			<%if trim(aparrNews_BBSSendData(6,xIdx))<>"0" then%>
			<img src="../image/mark/arrow_yellowS.gif" WIDTH="14" HEIGHT="11">
			<%end if%>
		</td>		
		<td width="160px">
			<a href="javascript:void(0);" onclick="afjToBBSDetail('<%=aparrNews_BBSSendData(0,xIdx)%>','<%=apsreNews_BBSSendAllCd%>',0);return false;">
				<%=afNews_ByteFormat(aparrNews_BBSSendData(7,xIdx),xBBSTitleByte)%>
			</a>
		</td>
		<td width>
			<%=afNews_ByteFormat(aparrNews_BBSSendData(8,xIdx),xBBSSubTitleByte)%>
		</td>
		</tr>
	<%next%>
	</table>
<br>
		
<%'*********掲示板情報(他投稿)①**********%>

  <%if apstrNews_BBSReceive1Title <> "" then%>
	<table height="25px" width="100%"><tr>
		<td width="5px"></td>
		<td bgcolor="<%=P_CON_NEWS_FieldColor%>">
		<p>　■
			<a href="javascript:void(0);" onclick="afjToBBSDefault('<%=apstrNews_BBSReceive1AllCd%>');return false;">
			  <%=apstrNews_BBSReceive1Title%>
			</a>
		</p>
		</td></tr>
	</table>
	<table width="100%">
	<%for xIdx=0 to apintNews_BBSReceive1Cnt-1%>
	<tr valign="top" height="22px">
		<td width="10px"></td>
		<td width="10px">
			<%if trim(aparrNews_BBSReceive1Data(1,xIdx))="1" then%>
			<img src="../image/mark/caution.gif" WIDTH="5" HEIGHT="16">
			<%end if%>
		</td>
		<td width="30px">
			<%if FORMAT(aparrNews_BBSReceive1Data(2,xIdx),"YYYY/MM/DD")>= FORMAT(dateadd("d",apintNews_NewDisplaySpan*-1,now),"YYYY/MM/DD") or _
			     FORMAT(aparrNews_BBSReceive1Data(4,xIdx),"YYYY/MM/DD")>= FORMAT(dateadd("d",apintNews_NewDisplaySpan*-1,now),"YYYY/MM/DD") then%>
			<img src="../image/mark/new.gif" WIDTH="26" HEIGHT="11">
			<%end if%>
		</td>
		<td width="20px">
			<%if trim(aparrNews_BBSReceive1Data(3,xIdx))<>"0" then%>
			<img src="../image/mark/file.gif" WIDTH="12" HEIGHT="15">
			<%end if%>
		</td>
		<td width="65px"><%=FORMAT(aparrNews_BBSReceive1Data(4,xIdx),"YYYY/MM/DD")%></td>
		<td width="145px">
			<%if trim(aparrNews_BBSReceive1Data(9,xIdx))="" then%>
				<%=aparrNews_BBSReceive1Data(5,xIdx)%>
			<%else%>
				<a HREF="mailto:<%=trim(aparrNews_BBSReceive1Data(9,xIdx))%>">
				<%=aparrNews_BBSReceive1Data(5,xIdx)%>
				</a>
			<%end if%>			
		</td>
		</td>
		<td width="15px">
			<%if trim(aparrNews_BBSReceive1Data(6,xIdx))<>"0" then%>
			<img src="../image/mark/arrow_redS.gif" WIDTH="14" HEIGHT="11">
			<%end if%>
		</td>		
		<td width="160px">
			<a href="javascript:void(0);" onclick="afjToBBSDetail('<%=aparrNews_BBSReceive1Data(0,xIdx)%>','<%=apstrNews_BBSReceive1AllCd%>',0);return false;">
				<%=afNews_ByteFormat(aparrNews_BBSReceive1Data(7,xIdx),xBBSTitleByte)%>
			</a>
		</td>
		<td width>
			<%=afNews_ByteFormat(aparrNews_BBSReceive1Data(8,xIdx),xBBSSubTitleByte)%>
		</td>
		</tr>
	<%next%>	
	</table>
	<br>
	<%end if%>

<%'*********掲示板情報(他投稿)②**********%>

  <%if apstrNews_BBSReceive2Title <> "" then%>
	<table height="25px" width="100%"><tr>
		<td width="5px"></td>
		<td bgcolor="<%=P_CON_NEWS_FieldColor%>">
		<p>　■
			<a href="javascript:void(0);" onclick="afjToBBSDefault('<%=apstrNews_BBSReceive2AllCd%>');return false;">
			  <%=apstrNews_BBSReceive2Title%>
			</a>
		</p>
		</td></tr>
	</table>
	<table width="100%">
	<%for xIdx=0 to apintNews_BBSReceive2Cnt-1%>
	<tr valign="top" height="22px">
		<td width="10px"></td>
		<td width="10px">
			<%if trim(aparrNews_BBSReceive2Data(1,xIdx))="1" then%>
			<img src="../image/mark/caution.gif" WIDTH="5" HEIGHT="16">
			<%end if%>
		</td>
		<td width="30px">
			<%if FORMAT(aparrNews_BBSReceive2Data(2,xIdx),"YYYY/MM/DD")>= FORMAT(dateadd("d",apintNews_NewDisplaySpan*-1,now),"YYYY/MM/DD") or _
			     FORMAT(aparrNews_BBSReceive2Data(4,xIdx),"YYYY/MM/DD")>= FORMAT(dateadd("d",apintNews_NewDisplaySpan*-1,now),"YYYY/MM/DD") then%>
			<img src="../image/mark/new.gif" WIDTH="26" HEIGHT="11">
			<%end if%>
		</td>
		<td width="20px">
			<%if trim(aparrNews_BBSReceive2Data(3,xIdx))<>"0" then%>
			<img src="../image/mark/file.gif" WIDTH="12" HEIGHT="15">
			<%end if%>
		</td>
		<td width="65px"><%=FORMAT(aparrNews_BBSReceive2Data(4,xIdx),"YYYY/MM/DD")%></td>
		<td width="145px">
			<%if trim(aparrNews_BBSReceive2Data(9,xIdx))="" then%>
				<%=aparrNews_BBSReceive2Data(5,xIdx)%>
			<%else%>
				<a HREF="mailto:<%=trim(aparrNews_BBSReceive2Data(9,xIdx))%>">
				<%=aparrNews_BBSReceive2Data(5,xIdx)%>
				</a>
			<%end if%>	
		</td>
		</td>
		<td width="15px">
			<%if trim(aparrNews_BBSReceive2Data(6,xIdx))<>"0" then%>
			<img src="../image/mark/arrow_redS.gif" WIDTH="14" HEIGHT="11">
			<%end if%>
		</td>		
		<td width="160px">
			<a href="javascript:void(0);" onclick="afjToBBSDetail('<%=aparrNews_BBSReceive2Data(0,xIdx)%>','<%=apstrNews_BBSReceive2AllCd%>',0);return false;">
				<%=afNews_ByteFormat(aparrNews_BBSReceive2Data(7,xIdx),xBBSTitleByte)%>
			</a>
		</td>
		<td width>
			<%=afNews_ByteFormat(aparrNews_BBSReceive2Data(8,xIdx),xBBSSubTitleByte)%>
		</td>
		</tr>
	<%next%>	
	</table>
	<br>
	<%end if%>

<%End If%>

<%If (Trim(CStr(SESSION("ComType"))) <> CON_ASPIT) And (Trim(CStr(SESSION("ComType"))) <> CON_SV) And apUsingIntra = True Then%>
	<table height="30px" width="100%"><tr>
		<td width="20px"><img src="../image/mark/indexred.gif" WIDTH="10px" HEIGHT="15px"></td>
		<td><b>社内情報交換（イントラネット）</b></td></tr>
	</table>
	<table width="100%">
	<%for xIdx=0 to apintNews_IntraCnt-1%>
	<tr valign="top" height="22px">
		<td width="10px"></td>
		<td width="10px">
			<%if trim(aparrNews_IntraData(1,xIdx))="1" then%>
			<img src="../image/mark/caution.gif" WIDTH="5" HEIGHT="16">
			<%end if%>
		</td>
		<td width="30px">
			<%if FORMAT(aparrNews_IntraData(2,xIdx),"YYYY/MM/DD")>= FORMAT(dateadd("d",apintNews_NewDisplaySpan*-1,now),"YYYY/MM/DD") or _
			     FORMAT(aparrNews_IntraData(4,xIdx),"YYYY/MM/DD")>= FORMAT(dateadd("d",apintNews_NewDisplaySpan*-1,now),"YYYY/MM/DD") then%>
			<img src="../image/mark/new.gif" WIDTH="26" HEIGHT="11">
			<%end if%>
		</td>
		<td width="20px">
			<%if trim(aparrNews_IntraData(3,xIdx))<>"0" then%>
			<img src="../image/mark/file.gif" WIDTH="12" HEIGHT="15">
			<%end if%>
		</td>
		<td width="65px"><%=FORMAT(aparrNews_IntraData(4,xIdx),"YYYY/MM/DD")%></td>
		<td width="145px">
			<%if trim(aparrNews_IntraData(9,xIdx))="" then%>
				<%=aparrNews_IntraData(5,xIdx)%>
			<%else%>
				<a HREF="mailto:<%=trim(aparrNews_IntraData(9,xIdx))%>">
				<%=aparrNews_IntraData(5,xIdx)%>
				</a>
			<%end if%>	
		</td>
		</td>
		<td width="15px">
			<%if trim(aparrNews_IntraData(6,xIdx))<>"0" then%>
				<%if trim(aparrNews_IntraData(10,xIdx))="1" then  '自投稿%>
				<img src="../image/mark/arrow_yellowS.gif" WIDTH="14" HEIGHT="11">
				<%else%>
				<img src="../image/mark/arrow_redS.gif" WIDTH="14" HEIGHT="11">
				<%end if%>
			<%end if%>
		</td>		
		<td width="160px">
			<a href="javascript:void(0);" onclick="afjToBBSDetail('<%=aparrNews_IntraData(0,xIdx)%>','<%=apstrNews_IntraAllCd%>',1);return false;">
				<%=afNews_ByteFormat(aparrNews_IntraData(7,xIdx),xBBSTitleByte)%>
			</a>
		</td>
		<td width>
			<%=afNews_ByteFormat(aparrNews_IntraData(8,xIdx),xBBSSubTitleByte)%>
		</td>
	</tr>
	<%next%>
	</table>
<%End If%>
<br>
</div>
</td>
</tr>
</table>
<%'画面遷移用フォーム%>
<form method="post" action="../top/pop_osirase.asp" name="frmOsirase" target="subWinOsirase" onsubmit="return false">
	<input type="hidden" name="hidOsiraseNo" value="<%=apstrNews_PopupOsirase%>">
	<input type="hidden" name="hidKinkyuFlg" value="<%=apstrNews_KinkyuFlg%>">
</form>
<form method="post" action name="frmNewsMenu" target="_top" onsubmit="return false">
	<input type="hidden" name="flg" value="0">
</form>
<form method="post" action="../BBS/detail.asp" name="frmBBSDetail" target="_top" onsubmit="return false">
	<input type="hidden" name="hidToukouCd" value="">
	<input type="hidden" name="hidToukouCdCsv" value="">
	<input type="hidden" name="hidIntraFlg" value="">
</form>
<form method="post" action="../BBS/default.asp" name="frmBBSDefault" target="_top" onsubmit="return false">
	<input type="hidden" name="hidBBSAllCd" value="">
</form>
<form method="post" action="../inf/meisai.asp" name="frmInf" target="_top" onsubmit="return false">
	<input type="hidden" name="hidToukouNo" value="">
	<input type="hidden" name="hidPhase" value="4">
</form>
<%If apstrNews_FrameFlag = "1" Then%>
</body>
</html>
<%End If%>
<%
End Sub



function afNews_ByteFormat(vString,vMaxByte)
'************************************************************************
'*  関数名      : Function afNews_ByteFormat()
'*  機能概要    : 指定バイト分切り出して返す
'*  引数        : ByVal vString  : 対象文字列(IN)
'*              : ByVal vMaxByte : バイト(IN)
'*  戻り値      : 切り出し後文字列
'*  備考        : ※指定バイトを超える場合は"..."を付加
'*  更新履歴    : Rev 7.8.31   新規作成  by 大庭
'************************************************************************
Dim xStringByte
Dim xIdx
Dim xChr
Dim xResultString
    
    xStringByte = 0 
    If Trim(vString) <> "" Then  
        For xIdx = 1 To Len(vString) 
            
            if xStringByte>=vMaxByte-1 then
                xResultString = xResultString  &  "..."
                exit for
            end if
            
            xChr = Mid(vString, xIdx, 1) 
            '２バイト文字は＋２ 
            If (Asc(xChr) And &HFF00) <> 0 Then 
                xStringByte = xStringByte + 2 
            Else 
                xStringByte = xStringByte + 1 
            End If 
            xResultString = xResultString + xChr
        Next 
    End If
    
    afNews_ByteFormat = xResultString
    
End Function



Sub asNews_DisplayMsg(apintMsgCd)
'************************************************************************
'*  関数名      : Sub asNews_DisplayMsg()
'*  機能概要    : ﾒｯｾｰｼﾞ表示HTML文作成
'*  引数        : ByVal apintMsgCd : ﾒｯｾｰｼﾞCD(IN)
'*  備考        :
'*  更新履歴    : Rev 7.8.31   新規作成  by 大庭
'************************************************************************
Dim xMsg    'ﾒｯｾｰｼﾞ

    Select Case apintMsgCd
    Case 0
        xMsg = "表示できるメニューがありません(管理者に問い合わせてください)"
    Case 0
        xMsg = "ポータルコントロールマスタが設定されていません(管理者に問い合わせてください)"   
    Case 99
        xMsg = "データベースエラー(管理者に問い合わせてください)"
    End Select  

    If apstrNews_FrameFlag = "1" Then
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="ss_menu.css">
</head>
<body bgcolor="PaleGoldenrod">
<%
    End If
%>
<table BORDER="0" CELLSPACING="0" CELLPADDING="0" align="center" height="100%" width="100%">
<tr align="center">
	<td NOWRAP align="center">
		<center>
		<font color="red"><strong><%=xMsg%></strong></font></center>
	</td>
</tr>
</table>
<%
    If apstrNews_FrameFlag = "1" Then
%>
</body>
</html>
<%
    End If
    
End Sub




Sub asNews_Javascript()
'************************************************************************
'*  関数名      : Sub asNews_Javascript()
'*  機能概要    : JavascriptのHtmlを出力する
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 12.2.16  新規作成 by 鈴木
'************************************************************************
%>
<script language="JavaScript">
<!--

    //お知らせポップアップ表示
    //パスワード変更画面との同時に開かないようにするため、
    //1秒後に開くようにする（PC除く）
    var subWinOsirase
    function asjSubWinOpen(xKinkyu, xOsiraseCnt, xWaitTime) {
        setTimeout("asjOpen('" + xKinkyu + "'," + xOsiraseCnt + ");", xWaitTime);
    }
    function asjOpen(xKinkyu, xOsiraseCnt) {
        var option

        // 緊急連絡先登録ﾒｯｾｰｼﾞの表示有無で高さの設定を変える
        if (xKinkyu == '1') {
            // 緊急連絡先ﾒｯｾｰｼﾞのみ(高さ低)
            if (xOsiraseCnt == 0) {
                option = 'width=700,height=180,top=240,left=320,'
            } else {
                // 緊急連絡先ﾒｯｾｰｼﾞ + お知らせ(標準高さ+ﾒｯｾｰｼﾞ分)
                option = 'width=700,height=500,top=240,left=320,'
            }
        } else {
            option = 'width=700,height=400,top=240,left=320,'
        }
        option = option + 'toolbar=no,menubar=no,scrollbars=no,'
        option = option + 'status=yes,location=no,resizable=no'

        subWinOsirase = window.open('', 'subWinOsirase', option);
        frmOsirase.submit();
    }

    //サブウィンドウ閉じる
    function asjSubWinOsiraseClose() {
        if (subWinOsirase != null) {
            subWinOsirase.close();
        }
    }

    //ボタン押下時
    function asjNewsClickButton(vAction) {
        frmNewsMenu.action = vAction
        frmNewsMenu.submit();
    }

    //掲示板へ
    function afjToBBSDefault(vAllCd) {
        frmBBSDefault.hidBBSAllCd.value = vAllCd;
        frmBBSDefault.submit();
    }
    //掲示板詳細へ
    //※Kbn=0:掲示板 / Kbn=1:社内情報交換
    function afjToBBSDetail(vCd, vAllCd, Kbn) {
        frmBBSDetail.hidToukouCd.value = vCd
        frmBBSDetail.hidToukouCdCsv.value = vAllCd
        frmBBSDetail.hidIntraFlg.value = Kbn;
        frmBBSDetail.submit();
    }

    //お知らせ詳細へ
    function afjToINFDetail(vCd) {
        frmInf.hidToukouNo.value = vCd
        frmInf.submit();
    }

    //MenuIDをSessionにｾｯﾄ
    function asSetToMenu(vMenuId) {
        document.frmToMenu.hidMenuId.value = vMenuId;
        document.frmToMenu.submit();
    }
//-->
</script>
<%
End Sub
%>
