<!-- default_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : default_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 
'*  更新履歴    : Rev 17.1.12  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902) ｱﾚﾙｹﾞﾝ情報に[*:後日登録]追加 by 酒匂
'*              : Rev 23.4.12  V2A9-98 食の安心情報サービス　リニューアル（s-1162） by 白水
'*              : Rev 24.8.30  V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'*              : Rev 25.1.22  V2A9-1156 食の安心情報サービス機能拡張の件（s-1371） by 吉村
'************************************************************************

'【デバッグモードフラグ】※food/common/const.aspで定義
'  フラグがTrueの場合、必要に応じてデバッグログの出力を行って下さい。
'  （引継ぎ変数値、SQL文、ajaxのエラーHTML、等）
agblnDebugMode = False
'agblnDebugMode = True
'  デバッグ情報コレクション
Dim apDebugInformation

'【ログ出力用名称】※food/common/const.aspで定義
'Ajax呼出時は適切に受け渡すこと
'Dim agstrLogName


'【ワーク作成処理用】
Dim apstrProcId             'プログラムID（"tmfk80" or "tcf080" or "tcf090"）
Dim aplngLayoutCode         'レイアウトCD（"tmfk80"でサンプル出力の場合に使用）
Dim apstrRefWorkCreateDate  '参照用ワーク作成日時（"tmfk80"の作成中データ、または"tcf090"で使用、"tcf080"の場合引継ぎ値）
Dim aplngKouteihyoIdCount   '調理工程表IDの全件数（"tcf080"用）
Dim apstrKouteihyoId        '調理工程表ID（"tcf080"用）
Dim aplngKouteiHistIdCount  '調理工程表履歴IDの全件数（"tcf080"用）
Dim apstrKouteiHistId       '調理工程表履歴ID（"tcf080"用）
Dim apblnLatestSnapshot     '最新スナップショットフラグ（"tcf080"用）
Dim apstrWorkCreateDate     'ワーク作成日時
Dim apstrServerName         'サーバー名
Dim aplngChouriKouteiKubun  '調理工程区分(1:半製品食材、2:業態メニュー、3:店舗メニュー)
Dim aplngKigyoCode          '企業CD
Dim aplngGyotaiode          '業態CD
Dim aplngTenpoCode          '店舗CD
Dim apstrMenuCode           'メニューCD
Dim aplngNewOrOldKubun      '新旧区分
Dim apstrPageBreakKey       '改ページkey
Dim apLayoutInfoDict        'レイアウト詳細情報リストのDictionary
Dim apcurCreateAmount       '出来上がり数量
Dim apblnIsTenpo            '店舗ユーザログインの場合True
Dim aplngResultCode         '結果コード
Dim aplngRetryCount         'リトライカウント（※『aplngRetryCount > 1』の場合はリトライ呼び出し）
Dim apRequestDataMap

Const P_CON_MAX_RETRY_COUNT = 3     'リトライ最大数
Const P_CON_RESULT_CODE_RETRY = 100 'リトライ要求

'**アレルゲン情報タブの項目数**
Const P_CON_ALLERGEN_COUNT_MAX  = 30    'アレルゲン情報

'【帳票出力用】
Dim bHeaderAdded            'SendHTMLHeader内で使用するグローバル変数（※変数名固定）
Dim apstrPdfType            '帳票種別（"tcr120_1":標準レイアウト１、"tcr120_2":標準レイアウト２）
Dim apstrPdfName            'PDFファイル名
Dim apstrPdfName2           'PDFファイル名2
Dim aplngZeiHyojiKbn        '税表示区分

'【調理工程区分】
Const P_CON_CHOURI_KBN_HANSEIHIN    = 1 '半製品食材
Const P_CON_CHOURI_KBN_GYOTAI       = 2 '業態メニュー
Const P_CON_CHOURI_KBN_TENPO        = 3 '店舗メニュー
'【新旧区分】
Const P_CON_NEWOLD_KUBUN_COMMON     = 0 '共通
Const P_CON_NEWOLD_KUBUN_NEW        = 2 '新


'************************************************************************
'*  クラス名    : Class LayoutInfo
'*  機能概要    : レイアウト詳細情報オブジェクト用クラス
'*  備考        : 
'*  更新履歴    : Rev 17.1.12  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 19.1.25 No.18_058 食の安心の改善要件(s-902) ｱﾚﾙｹﾞﾝ情報に[*:後日登録]追加 by 酒匂
'************************************************************************
Class LayoutInfo
    Public ColumnId         '帳票項目ID
    Public ContentsId       '表示内容ID
    Public ColumnLabel      '帳票項目名
    Public EditStyle        '表示位置
    Public RoundingMethod   '端数処理区分
    Public RoundingDigit    '端数処理有効桁数
    Public OutputFormat     '出力書式
    Public HideFlag         '項目非表示化
    Public HideFromTenpo    '店舗非表示化
    Public HideIfNoInput    '未入力時非表示化
    Public InputValue       '入力値
    Public ContentsKubun    '表示内容区分
    Public Source           '入力元
    Public MaxByteLength    '列バイト数
    
    Public Sub Class_Initialize() '初期化処理（定義必須）
    End Sub
    
    Public Sub Class_Terminate() '後処理（定義必須）
    End Sub
    
    Public Property Get IsDisplay()
    '************************************************************************
    '*  関数名      : Public Property Get IsDisplay
    '*  機能概要    : 表示可否の取得
    '*  引数        : 無し
    '*  戻り値      : 表示可否
    '************************************************************************
        IsDisplay = True
        If HideFlag = True Then
            IsDisplay = False
        Else
            If HideFromTenpo = True And apblnIsTenpo Then
                IsDisplay = False
            Else
                If HideIfNoInput = True And (IsNull(InputValue) Or InputValue = "") Then
                    IsDisplay = False
                End If
            End If
        End If
    End Property
    
    Public Property Get OutputValue()
    '************************************************************************
    '*  関数名      : Public Property Get OutputValue
    '*  機能概要    : 出力値の取得
    '*  引数        : 無し
    '*  戻り値      : 出力値
    '************************************************************************
        Dim xValue
        Dim xIdx
        
        xValue = InputValue
        
        On Error Resume Next 'Requere Ignore Errors
        
        Select Case cfNullToDefault(RoundingMethod, 9)
        Case G_CON_HASU_SHORI_METHOD_FLOOR, G_CON_HASU_SHORI_METHOD_ROUND, G_CON_HASU_SHORI_METHOD_CEILING
            '端数処理とカンマフォーマット
            xValue = cfCalculateHasuByDigit(xValue, RoundingDigit, RoundingMethod)
            xValue = cfFormatCommaNumberTrimZero(xValue, RoundingDigit)
            If ContentsId = "R06_040" And xValue = "0" Then
                '食材使用量は0の場合空文字に変換
                xValue = ""
            End If
            
            '表示領域を超えた場合は「*********」表示
            If MaxByteLength > 0 Then
                If GetByteLength(xValue) > MaxByteLength Then
                    xValue = ""
                    For xIdx = 1 To MaxByteLength
                        xValue = xValue & "*"
                    Next
                End If
            End If
        Case Else
            '端数処理なし
        End Select
        
        '日付フォーマット
        Select Case cfNullToDefault(OutputFormat, 0)
        Case 1
            If IsDate(xValue) Then
                'yyyy/MM/dd
                xValue = cfFormatDateYMD(xValue)
            Else
                xValue = ""
            End If
        Case 2
            If IsDate(xValue) Then
                'yyyy年MM月dd日
                xValue = cfFormatDateNengappi(xValue)
            Else
                xValue = ""
            End If
        Case 3
            If IsDate(xValue) Then
                'yyyy/MM/dd HH:mm
                xValue = cfFormatDateTimeYMDHM(xValue)
            Else
                xValue = ""
            End If
        Case 4
            If IsDate(xValue) Then
                'yyyy年MM月dd日 HH:mm
                xValue = cfFormatDateTimeNengappiHM(xValue)
            Else
                xValue = ""
            End If
        Case Else
            '日付フォーマットなし
        End Select
        
        'アレルゲンコード変換
        If ColumnId > "R11_A00" And ColumnId < "R11_A99" Then
            If IsNull(xValue) Then
                xValue = "－"
            Else
                Select Case xValue
                Case "1"
                    xValue = "○"
                Case "2"
                    xValue = "×"
                Case "*"
                    xValue = "＊"
                Case Else
                    xValue = "－"
                End Select
            End If
        End If
        
        On Error GoTo 0
        
        OutputValue = cfNullToDefault(xValue, "")
        
    End Property
    
    Private Function GetByteLength(ByVal vValue)
        Dim xLength
        Dim xChar
        Dim xIdx
        xLength = 0
        For xIdx = 1 To Len(vValue)
            xChar = Mid(vValue, xIdx, 1)
            If (Asc(xChar) And &HFF00) = 0 Then
                xLength = xLength + 1
            Else
                xLength = xLength + 2
            End If
        Next
        GetByteLength = xLength
    End Function
End Class
%>
