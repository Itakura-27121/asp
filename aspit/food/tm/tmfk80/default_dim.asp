<!-- common_dim.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : common_dim.asp
'*  機能概要    : モジュールグローバル変数の宣言
'*  備考        : 定数はdefault_const.asp
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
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

'【FC区分】
'0:G_CON_FC_MODE_NORMAL、1:G_CON_FC_MODE_SEE、2:G_CON_FC_MODE_SER、3:G_CON_FC_MODE_SVR
Dim aplngFcMode

'【タイトル】
Dim apstrTitle

'【サブタイトル】
Dim apstrSubTitle

'【エラーコード】
Dim aplngErrorCode
    aplngErrorCode = G_CON_RESULT_CODE_SUCCESSFUL

'【処理モード】
Dim aplngDefault_ShoriMode
    aplngDefault_ShoriMode = P_CON_SHORI_MODE_KENSAKU

'【セレクト・レイヤ向け】
Dim apstrKitenDay               '基点日
Dim aplngKessanDay              '決算日
Dim aplngGatsudoFlg             '月度ﾌﾗｸﾞ
Dim apstrGatsudo                '月度
Dim apstrEndDay                 '月度終了日


'【検索画面用】
Dim apLayoutListDBResult        'レイアウトリストのDBResult
Dim apColumnInfo1List()         '標準レイアウト１の項目情報オブジェクトのリスト
Dim apColumnInfo2List()         '標準レイアウト２の項目情報オブジェクトのリスト
Dim aplngLayoutCode             'レイアウトCD
Dim apstrLayoutName             'レイアウト名称
Dim aplngBaseLayoutCode         '標準レイアウトCD
Dim apLayoutDetailDBResult      'レイアウト詳細情報のDBResult

Dim aplngResultCode             '結果コード
Dim apstrWorkCreateDate         'ワーク作成日時


Dim apRequestDataMap
Dim apPageMoveUtil
Dim aplngPageMove




'************************************************************************
'*  クラス名    : Class ColumnInfo
'*  機能概要    : 項目情報オブジェクト用クラス
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
Class ColumnInfo
    Public ColNumber            '項目No
    Public ColumnId             '帳票項目ID
    Public DisplayFlag          '表示
    Public DisabledDisplayFlag  '非表示化可否
    Public ByteCountColumnLabel '帳票項目名バイト数
    Public EnableColumnLabel    '帳票項目名設定可否
    Public RequireColumnLabel   '帳票項目名要否
    Public ColumnLabel          '帳票項目名
    Public ContentsInfoList()   '表示内容オブジェクトのリスト
    Public EnablePosition       '表示位置設定可否
    Public EnableRounding       '端数処理設定可否
    Public EnableDateTimeFormat '日時書式設定可否
    Public EnableDateFormat     '日付書式設定可否
    Public EnableHideToTenpo    '店舗非表示化設定可否
    Public EnableHideByNoData   '未入力時非表示化設定可否
    
    Public Sub Class_Initialize() '初期化処理（定義必須）
    End Sub
    
    Public Sub Class_Terminate() '後処理（定義必須）
    End Sub
    
    Public Sub SetContentsInfoList(ByVal vContentsInfoList)
    '************************************************************************
    '*  関数名      : Public Sub SetContentsInfoList
    '*  機能概要    : 表示内容オブジェクトのリストの設定
    '*  引数        : ByVal vContentsInfoList : 表示内容オブジェクトのリスト
    '************************************************************************
        Dim xContentsIdx
        Erase ContentsInfoList
        For xContentsIdx = 0 To UBound(vContentsInfoList)
            Redim Preserve ContentsInfoList(xContentsIdx)
            Set ContentsInfoList(xContentsIdx) = New ContentsInfo
            ContentsInfoList(xContentsIdx).ContentsId = vContentsInfoList(xContentsIdx).ContentsId
            ContentsInfoList(xContentsIdx).ContentsName = vContentsInfoList(xContentsIdx).ContentsName
            ContentsInfoList(xContentsIdx).DefaultColumnLabel = vContentsInfoList(xContentsIdx).DefaultColumnLabel
            ContentsInfoList(xContentsIdx).FormatType = vContentsInfoList(xContentsIdx).FormatType
            ContentsInfoList(xContentsIdx).DefaultPosition = vContentsInfoList(xContentsIdx).DefaultPosition
        Next
    End Sub
    
    Public Property Get UBoundContentsInfoList()
    '************************************************************************
    '*  関数名      : Public Property Get UBoundContentsInfoList
    '*  機能概要    : UBound(ContentsInfoList)の取得
    '*  引数        : 無し
    '*  戻り値      : UBound(ContentsInfoList)
    '************************************************************************
        UBoundContentsInfoList = UBound(ContentsInfoList)
    End Property
End Class



'************************************************************************
'*  クラス名    : Class ContentsInfo
'*  機能概要    : 表示内容オブジェクト用クラス
'*  備考        : 
'*  更新履歴    : Rev 16.12.15 No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'************************************************************************
Class ContentsInfo
    Public ContentsId           '表示内容ID
    Public ContentsName         '表示内容名称
    Public DefaultColumnLabel   '標準帳票項目名
    Public FormatType           '書式種別
    Public DefaultPosition      '標準表示位置
    
    Public Sub Class_Initialize() '初期化処理（定義必須）
    End Sub
    
    Public Sub Class_Terminate() '後処理（定義必須）
    End Sub
End Class

%>
