VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "UploadFormat"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'************************************************************************
'*  クラス名  : UploadFormat
'*  機能概要  : アップロードフォーマット関係の情報をまとめたクラス
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*            : Rev 13.10.9  No.13_017 国分(商品検索改修) 各種改修 by 吉村
'************************************************************************

'標準フォーマットにおけるヘッダ項目数
Private Const C_HEADER_COLUMN_SIZE As Integer = 21
'標準フォーマットにおける明細項目数
Private Const C_MEISAI_COLUMN_SIZE As Integer = 54
'ヘッダ項目互換マッピング項目数
Private Const C_HEADER_MAPPING_NUM As Integer = 2
'明細項目互換マッピング項目数
Private Const C_MEISAI_MAPPING_NUM As Integer = 3
'テンプレートシートにおけるヘッダ行オフセット
Private Const C_HEADER_ROW_OFFSET As Integer = 5
'テンプレートシートにおける明細行オフセット
Private Const C_MEISAI_ROW_OFFSET As Integer = 35
'テンプレートシートにおける明細列オフセット
Private Const C_MEISAI_COL_OFFSET = 1
'ヘッダ項目名配列（コンストラクタで初期化）
Private m_HEADER_COLNAME() As String
'明細項目名配列（コンストラクタで初期化）
Private m_MEISAI_COLNAME() As String

'ヘッダ項目配列
Private mHeaderArray(C_HEADER_COLUMN_SIZE - 1) As String
'ヘッダ項目互換マッピング配列
Private mHeaderMappingArray(C_HEADER_MAPPING_NUM - 1) As String
'ヘッダ項目互換マッピング位置情報配列
Private mHeaderMappingPositionArray(C_HEADER_MAPPING_NUM - 1) As Integer
'明細項目配列
Private mMeisaiArray(C_MEISAI_COLUMN_SIZE - 1) As String
'明細項目位置情報配列
Private mMeisaiPositionArray(C_MEISAI_COLUMN_SIZE - 1) As Integer
'明細項目互換マッピング配列
Private mMeisaiMappingArray(C_MEISAI_MAPPING_NUM - 1) As String
'明細項目互換マッピング位置情報配列
Private mMeisaiMappingPositionArray(C_MEISAI_MAPPING_NUM - 1) As Integer

'項目配列の設定前は空
Private mIsEmpty As Boolean
'新規のシート数計算用
Private mNewCount As Integer


'************************************************************************
'*  関数名    : Private Sub Class_Initialize
'*  機能概要  : コンストラクタ
'*  引数      : なし
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Private Sub Class_Initialize()
    Dim xColIdx As Integer
    mIsEmpty = True
    'ヘッダ項目名配列の初期化
    ReDim m_HEADER_COLNAME(C_HEADER_COLUMN_SIZE - 1)
    m_HEADER_COLNAME(0) = "見積書削除フラグ"
    m_HEADER_COLNAME(1) = "見積書番号"
    m_HEADER_COLNAME(2) = "会計単位"
    m_HEADER_COLNAME(3) = "見積先"
    m_HEADER_COLNAME(4) = "得意先CD"
    m_HEADER_COLNAME(5) = "得意先表示名"
    m_HEADER_COLNAME(6) = "得意先担当者名"
    m_HEADER_COLNAME(7) = "提出日"
    m_HEADER_COLNAME(8) = "単価基準日"
    m_HEADER_COLNAME(9) = "見積有効期限"
    m_HEADER_COLNAME(10) = "納品場所"
    m_HEADER_COLNAME(11) = "支払条件"
    m_HEADER_COLNAME(12) = "見積者住所１"
    m_HEADER_COLNAME(13) = "見積者住所２"
    m_HEADER_COLNAME(14) = "見積者名"
    m_HEADER_COLNAME(15) = "見積者TEL"
    m_HEADER_COLNAME(16) = "見積者FAX"
    m_HEADER_COLNAME(17) = "見積者メールアドレス"
    m_HEADER_COLNAME(18) = "摘要"
    m_HEADER_COLNAME(19) = "ヘッダキーワード"
    m_HEADER_COLNAME(20) = "発行区分"
    
    '明細項目名配列の初期化
    ReDim m_MEISAI_COLNAME(C_MEISAI_COLUMN_SIZE - 1)
    m_MEISAI_COLNAME(0) = "国分商品コード"
    m_MEISAI_COLNAME(1) = "見積先商品コード"
    m_MEISAI_COLNAME(2) = "JANコード"
    m_MEISAI_COLNAME(3) = "商品名称"
    m_MEISAI_COLNAME(4) = "規格"
    m_MEISAI_COLNAME(5) = "入数"
    m_MEISAI_COLNAME(6) = "単位"
    m_MEISAI_COLNAME(7) = "温度帯"
    m_MEISAI_COLNAME(8) = "賞味期間"
    m_MEISAI_COLNAME(9) = "賞味期間単位"
    m_MEISAI_COLNAME(10) = "配送ロット数"
    m_MEISAI_COLNAME(11) = "配送ロット数単位"
    m_MEISAI_COLNAME(12) = "PBNBサイン"
    m_MEISAI_COLNAME(13) = "配送形態"
    m_MEISAI_COLNAME(14) = "メーカーコード"
    m_MEISAI_COLNAME(15) = "メーカー表示名称"
    m_MEISAI_COLNAME(16) = "仕入先コード"
    m_MEISAI_COLNAME(17) = "仕入先表示名称"
    m_MEISAI_COLNAME(18) = "生販単価"
    m_MEISAI_COLNAME(19) = "納価"
    m_MEISAI_COLNAME(20) = "仕入割戻区分"
    m_MEISAI_COLNAME(21) = "仕入割戻"
    m_MEISAI_COLNAME(22) = "仕入条件1区分"
    m_MEISAI_COLNAME(23) = "仕入条件1"
    m_MEISAI_COLNAME(24) = "仕入条件2区分"
    m_MEISAI_COLNAME(25) = "仕入条件2"
    m_MEISAI_COLNAME(26) = "約定条件1区分"
    m_MEISAI_COLNAME(27) = "約定条件1"
    m_MEISAI_COLNAME(28) = "約定条件2区分"
    m_MEISAI_COLNAME(29) = "約定条件2"
    m_MEISAI_COLNAME(30) = "売上割戻区分"
    m_MEISAI_COLNAME(31) = "売上割戻"
    m_MEISAI_COLNAME(32) = "役務収益区分"
    m_MEISAI_COLNAME(33) = "役務収益"
    m_MEISAI_COLNAME(34) = "物流費区分"
    m_MEISAI_COLNAME(35) = "物流費"
    m_MEISAI_COLNAME(36) = "売上総利益額"
    m_MEISAI_COLNAME(37) = "売上総利益率"
    m_MEISAI_COLNAME(38) = "限界利益額"
    m_MEISAI_COLNAME(39) = "限界利益率"
    m_MEISAI_COLNAME(40) = "備考"
    m_MEISAI_COLNAME(41) = "明細キーワード"
    m_MEISAI_COLNAME(42) = "初回入庫日"
    m_MEISAI_COLNAME(43) = "初回在庫数"
    m_MEISAI_COLNAME(44) = "在庫先"
    m_MEISAI_COLNAME(45) = "出庫単位"
    m_MEISAI_COLNAME(46) = "返品可否"
    m_MEISAI_COLNAME(47) = "返品可否(コメント)"
    m_MEISAI_COLNAME(48) = "規格書取得有無"
    m_MEISAI_COLNAME(49) = "規格書取得有無(コメント)"
    m_MEISAI_COLNAME(50) = "採用情報"
    m_MEISAI_COLNAME(51) = "採用情報（コメント）"
    m_MEISAI_COLNAME(52) = "採用日"
    m_MEISAI_COLNAME(53) = "行終了フラグ"
    
    '明細位置情報の初期化
    For xColIdx = 0 To MEISAI_COLUMN_SIZE() - 1
        mMeisaiPositionArray(xColIdx) = -1
    Next
    
    'ヘッダ項目互換マッピング配列の初期化
    mHeaderMappingArray(0) = "見積者住所"
    mHeaderMappingArray(1) = "見積者会社名/部署名"
    '12:見積者住所１（見積者住所）
    mHeaderMappingPositionArray(0) = 12
    '13:見積者住所２（見積者会社名/部署名）
    mHeaderMappingPositionArray(1) = 13
    
    '明細項目互換マッピング配列の初期化
    mMeisaiMappingArray(0) = "KK商品コード"
    mMeisaiMappingArray(1) = "商品名"
    mMeisaiMappingArray(2) = "メーカー名"
    '0:国分商品コード
    mMeisaiMappingPositionArray(0) = 0
    '3:商品名称
    mMeisaiMappingPositionArray(1) = 3
    '15:メーカー表示名称
    mMeisaiMappingPositionArray(2) = 15
    
    'カウンタ初期化
    mNewCount = 0
End Sub

'************************************************************************
'*  関数名    : Private Sub Class_Terminate
'*  機能概要  : デストラクタ（特に処理なし）
'*  引数      : なし
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Private Sub Class_Terminate()

End Sub

'afGetFormatType用の疑似定数
Public Property Get 標準フォーマット() As Integer
    標準フォーマット = 0
End Property

'afGetFormatType用の疑似定数
Public Property Get 互換フォーマット() As Integer
    互換フォーマット = 1
End Property

'afGetFormatType用の疑似定数
Public Property Get エラー() As Integer
    エラー = -1
End Property

'************************************************************************
'*  関数名    : Public Function afGetFormatType
'*  機能概要  : CSVファイルの先頭行配列を元に、フォーマットタイプを判定する
'*  引数      : ByRef rFirstRowArray() : CSVファイルの先頭行配列
'*  戻り値    : 0:標準フォーマット、1:互換フォーマット、-1:エラー
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Public Function afGetFormatType(ByRef rFirstRowArray() As String) As Integer
    Dim xColIdx As Integer
    Dim xIdx As Integer
    Dim xIdx2 As Integer
    
    afGetFormatType = エラー
    
    If IsNull(rFirstRowArray) Then
        Exit Function
    End If
    If UBound(rFirstRowArray) = HEADER_COLUMN_SIZE() + MEISAI_COLUMN_SIZE() - 1 Then
        '標準フォーマットの条件を満たすか検査
        afGetFormatType = 標準フォーマット
        For xIdx = 0 To UBound(rFirstRowArray)
            xColIdx = xIdx - HEADER_COLUMN_SIZE()
            If xIdx < HEADER_COLUMN_SIZE() Then
                If rFirstRowArray(xIdx) <> HEADER_COLNAME(xIdx) Then
                    afGetFormatType = エラー
                    For xIdx2 = 0 To C_HEADER_MAPPING_NUM - 1
                        If xIdx = mHeaderMappingPositionArray(xIdx2) And rFirstRowArray(xIdx) = mHeaderMappingArray(xIdx2) Then
                            '標準互換
                            afGetFormatType = 標準フォーマット
                            Exit For
                        End If
                    Next
                    If afGetFormatType = エラー Then
                        Exit For
                    End If
                End If
            ElseIf (xIdx >= HEADER_COLUMN_SIZE()) And (xColIdx < MEISAI_COLUMN_SIZE()) Then
                If rFirstRowArray(xIdx) <> MEISAI_COLNAME(xColIdx) Then
                    afGetFormatType = エラー
                    Exit For
                End If
            End If
        Next
    End If
    
    If afGetFormatType = エラー Then
        '互換フォーマットの条件を満たすか検査
        For xIdx = 0 To UBound(rFirstRowArray)
            For xColIdx = 0 To MEISAI_COLUMN_SIZE() - 1
                If rFirstRowArray(xIdx) = MEISAI_COLNAME(xColIdx) Then
                    If mMeisaiPositionArray(xColIdx) >= 0 Then
                        '明細項目の重複があるのでエラー
                        afGetFormatType = エラー
                        Exit Function
                    Else
                        afGetFormatType = 互換フォーマット
                        mMeisaiPositionArray(xColIdx) = xIdx
                    End If
                End If
            Next
            For xColIdx = 0 To C_MEISAI_MAPPING_NUM - 1
                If rFirstRowArray(xIdx) = mMeisaiMappingArray(xColIdx) Then
                    If mMeisaiPositionArray(mMeisaiMappingPositionArray(xColIdx)) >= 0 Then
                        '明細項目の重複があるのでエラー
                        afGetFormatType = エラー
                        Exit Function
                    Else
                        afGetFormatType = 互換フォーマット
                        mMeisaiPositionArray(mMeisaiMappingPositionArray(xColIdx)) = xIdx
                    End If
                End If
            Next
        Next
    End If
    
End Function


'************************************************************************
'*  関数名    : Public Property Let CsvArray
'*  機能概要  : データ配列をヘッダ・明細毎にフィールドにセットする（標準フォーマット用）
'*  引数      : ByRef rCsvArray() : データ配列
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Public Property Let CsvArray(ByRef rCsvArray() As String)
    Dim xColIdx As Integer
    Dim xIdx
    'フィールドにコピーする
    For xIdx = 0 To UBound(rCsvArray)
        xColIdx = xIdx - HEADER_COLUMN_SIZE()
        If xIdx < HEADER_COLUMN_SIZE() Then
            mHeaderArray(xIdx) = rCsvArray(xIdx)
        ElseIf (xIdx >= HEADER_COLUMN_SIZE()) And (xColIdx < MEISAI_COLUMN_SIZE()) Then
            mMeisaiArray(xColIdx) = rCsvArray(xIdx)
        Else
            Exit For
        End If
    Next
    mIsEmpty = False
End Property

'************************************************************************
'*  関数名    : Public Property Let CsvArrayMeisai
'*  機能概要  : データ配列を明細位置情報からフィールドにセットする（互換フォーマット用）
'*  引数      : ByRef rCsvArray() : データ配列
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Public Property Let CsvArrayMeisai(ByRef rCsvArray() As String)
    Dim xColIdx As Integer
    'フィールドにコピーする
    For xColIdx = 0 To MEISAI_COLUMN_SIZE() - 1
        If mMeisaiPositionArray(xColIdx) >= 0 Then
            mMeisaiArray(xColIdx) = rCsvArray(mMeisaiPositionArray(xColIdx))
        End If
    Next
    mIsEmpty = False
End Property

'************************************************************************
'*  関数名    : Public Property Get IsNewHeader
'*  機能概要  : 新規ヘッダ行か否か判定して返却する
'*  引数      : なし
'*  戻り値    : ヘッダ行が必須データを含む場合True
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Public Property Get IsNewHeader() As Boolean
    IsNewHeader = False
    
    '現在が空の場合は無条件でNG
    If mIsEmpty Then
        Exit Property
    End If
    '1 : 見積書番号
    If IsNull(mHeaderArray(1)) Or mHeaderArray(1) = "" Then Exit Property
    '2～6 : 会計単位～得意先担当者名についてはとりあえず必須としない。
    IsNewHeader = True
End Property

'************************************************************************
'*  関数名    : Public Property Get ExistMeisai
'*  機能概要  : 明細データがあるかどうか判定する
'*  引数      : なし
'*  戻り値    : 一つ以上項目がある場合True
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Public Property Get ExistMeisai() As Boolean
    Dim xColIdx As Integer
    
    ExistMeisai = False
    
    '現在が空の場合は無条件でNG
    If mIsEmpty Then
        Exit Property
    End If
    
    '最終列を除き、全件空ならば明細なし
    For xColIdx = 0 To UBound(mMeisaiArray) - 1
        If Not (IsNull(mMeisaiArray(xColIdx))) And mMeisaiArray(xColIdx) <> "" Then
            ExistMeisai = True
            Exit Property
        End If
    Next
End Property

'************************************************************************
'*  関数名    : Public Sub asPutHeaderValuesToSheet
'*  機能概要  : ヘッダ項目を指定されたシートにセットする
'*  引数      : ByVal vSheet : ワークシート
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*            : Rev 13.10.9  No.13_017 国分(商品検索改修) 行シフト対応 by 吉村
'************************************************************************
Public Sub asPutHeaderValuesToSheet(ByVal vSheet As Worksheet)
    Dim TypeDefinition As New TypeDefinition
    Const xCol As Long = 4
    ' 0 : D3 : 見積書削除フラグ（0:更新/1:削除）
    vSheet.Cells(3, xCol) = mHeaderArray(0)
    ' 1 : D4・D7 : 見積書番号
    vSheet.Cells(4, xCol) = mHeaderArray(1)
    If Not (IsNumeric(mHeaderArray(1))) Then
        vSheet.Shapes("Option更新").OLEFormat.Object.Enabled = False
        vSheet.Shapes("Option更新").OLEFormat.Object.Visible = False
    End If
    vSheet.Shapes("Option新規").OLEFormat.Object.Value = 1
    mHeaderArray(1) = "NEW"
    vSheet.Cells(7, xCol) = mHeaderArray(1)
    ' 2 : D8 : 会計単位
    vSheet.Cells(8, xCol) = afRemove角括弧(mHeaderArray(2))
    ' 3 : D9 : 見積先（1:得意先/2:量販店）
    vSheet.Cells(9, xCol) = TypeDefinition.cfGetText("見積先", mHeaderArray(3))
    ' 4 : D10 : 得意先CD
    vSheet.Cells(10, xCol) = afRemove角括弧(mHeaderArray(4))
    ' 5 : D11 : 得意先表示名
    vSheet.Cells(11, xCol) = mHeaderArray(5)
    ' 6 : D12 : 得意先担当者名
    vSheet.Cells(12, xCol) = mHeaderArray(6)
    ' 7 : D13 : 提出日
    vSheet.Cells(13, xCol) = afNullToシステム日付(mHeaderArray(7))
    ' 8 : D14 : 単価基準日
    vSheet.Cells(14, xCol) = afNullToシステム日付(mHeaderArray(8))
    ' 9 : D15 : 見積有効期限
    vSheet.Cells(15, xCol) = mHeaderArray(9)
    '10 : D16 : 納品場所
    vSheet.Cells(16, xCol) = mHeaderArray(10)
    '11 : D17 : 支払条件
    vSheet.Cells(17, xCol) = mHeaderArray(11)
    '12 : D20 : 見積者住所１（見積者住所）
    vSheet.Cells(20, xCol) = mHeaderArray(12)
    '13 : D18 : 見積者住所２（見積者会社名/部署名）
    vSheet.Cells(18, xCol) = mHeaderArray(13)
    '14 : D19 : 見積者名
    vSheet.Cells(19, xCol) = mHeaderArray(14)
    '15 : D21 : 見積者TEL
    vSheet.Cells(21, xCol) = mHeaderArray(15)
    '16 : D22 : 見積者FAX
    vSheet.Cells(22, xCol) = mHeaderArray(16)
    '17 : D23 : 見積者メールアドレス
    vSheet.Cells(23, xCol) = mHeaderArray(17)
    '18 : D24 : 摘要
    vSheet.Cells(24, xCol) = mHeaderArray(18)
    '19 : D27 : 備考（キーワード）
    vSheet.Cells(27, xCol) = mHeaderArray(19)
    '20 : D28 : 発行区分（0:更新/1:削除）
    vSheet.Cells(28, xCol) = TypeDefinition.cfGetText("発行区分", mHeaderArray(20))
End Sub

'************************************************************************
'*  関数名    : Public Sub asPutMeisaiValuesToSheet
'*  機能概要  : 明細項目を指定されたシートにセットする
'*  引数      : ByVal vSheet  : ワークシート
'*            : ByVal vRowIdx : 明細行インデックス（1～）
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*            : Rev 13.10.9  No.13_017 国分(商品検索改修) 列並べ替え対応 by 吉村
'************************************************************************
Public Sub asPutMeisaiValuesToSheet(ByVal vSheet As Worksheet, ByVal vRowIdx As Long)
    Dim TypeDefinition As New TypeDefinition
    Dim xRow As Long
    xRow = C_MEISAI_ROW_OFFSET + vRowIdx
    ' - :  Axx : 明細行番号
    vSheet.Cells(xRow, 1).Formula = "=明細行番号($E$2, ROW())"
    ' 0 :  Bxx : 国分商品コード（KKコード）
    vSheet.Cells(xRow, 2) = afRemove角括弧(mMeisaiArray(0))
    ' 1 :  Cxx : 見積先商品コード（得意先コード）
    vSheet.Cells(xRow, 3) = afRemove角括弧(mMeisaiArray(1))
    ' 2 :  Dxx : JANコード
    vSheet.Cells(xRow, 4) = afRemove角括弧(mMeisaiArray(2))
    ' 3 :  Gxx : 商品名称
    vSheet.Cells(xRow, 7) = mMeisaiArray(3)
    ' 4 :  Hxx : 規格
    vSheet.Cells(xRow, 8) = mMeisaiArray(4)
    ' 5 :  Ixx : 入数
    vSheet.Cells(xRow, 9) = mMeisaiArray(5)
    ' 6 :  Jxx : 単位
    vSheet.Cells(xRow, 10) = TypeDefinition.cfGetText("単位", mMeisaiArray(6))
    ' 7 :  Kxx : 温度帯
    vSheet.Cells(xRow, 11) = TypeDefinition.cfGetText("温度帯", mMeisaiArray(7))
    ' 8 :  Lxx : 賞味期間
    vSheet.Cells(xRow, 12) = mMeisaiArray(8)
    ' 9 :  Mxx : 賞味期間単位
    vSheet.Cells(xRow, 13) = TypeDefinition.cfGetText("賞味期間単位", mMeisaiArray(9))
    '10 :  Nxx : 配送ロット数
    vSheet.Cells(xRow, 14) = mMeisaiArray(10)
    '11 :  Oxx : 配送ロット数単位
    vSheet.Cells(xRow, 15) = TypeDefinition.cfGetText("配送ロット数単位", mMeisaiArray(11))
    '12 :  Pxx : PBNBサイン（PBサイン）
    vSheet.Cells(xRow, 16) = TypeDefinition.cfGetText("PBNBサイン", mMeisaiArray(12))
    '13 :  Qxx : 配送形態
    vSheet.Cells(xRow, 17) = TypeDefinition.cfGetText("配送形態", mMeisaiArray(13))
    '14 :  Exx : メーカーコード
    vSheet.Cells(xRow, 5) = afRemove角括弧(mMeisaiArray(14))
    '15 :  Fxx : メーカー表示名称
    vSheet.Cells(xRow, 6) = mMeisaiArray(15)
    '16 :  Rxx : 仕入先コード
    vSheet.Cells(xRow, 18) = afRemove角括弧(mMeisaiArray(16))
    '17 :  Sxx : 仕入先表示名称
    vSheet.Cells(xRow, 19) = mMeisaiArray(17)
    '18 :  Txx : 生販単価
    vSheet.Cells(xRow, 20) = mMeisaiArray(18)
    '19 :  Uxx : 納価
    vSheet.Cells(xRow, 21) = mMeisaiArray(19)
    '20 :  Vxx : 仕入割戻区分
    vSheet.Cells(xRow, 22) = TypeDefinition.cfGetText("率額区分", mMeisaiArray(20))
    '21 :  Wxx : 仕入割戻
    vSheet.Cells(xRow, 23) = mMeisaiArray(21)
    '22 :  Xxx : 仕入条件1区分
    vSheet.Cells(xRow, 24) = TypeDefinition.cfGetText("率額区分", mMeisaiArray(22))
    '23 :  Yxx : 仕入条件1
    vSheet.Cells(xRow, 25) = mMeisaiArray(23)
    '24 :  Zxx : 仕入条件2区分
    vSheet.Cells(xRow, 26) = TypeDefinition.cfGetText("率額区分", mMeisaiArray(24))
    '25 : AAxx : 仕入条件2
    vSheet.Cells(xRow, 27) = mMeisaiArray(25)
    '26 : ABxx : 約定条件1区分
    vSheet.Cells(xRow, 28) = TypeDefinition.cfGetText("率額区分", mMeisaiArray(26))
    '27 : ACxx : 約定条件1
    vSheet.Cells(xRow, 29) = mMeisaiArray(27)
    '28 : ADxx : 約定条件2区分
    vSheet.Cells(xRow, 30) = TypeDefinition.cfGetText("率額区分", mMeisaiArray(28))
    '29 : AExx : 約定条件2
    vSheet.Cells(xRow, 31) = mMeisaiArray(29)
    '30 : AFxx : 売上割戻区分
    vSheet.Cells(xRow, 32) = TypeDefinition.cfGetText("率額区分", mMeisaiArray(30))
    '31 : AGxx : 売上割戻
    vSheet.Cells(xRow, 33) = mMeisaiArray(31)
    '32 : AHxx : 役務収益区分
    vSheet.Cells(xRow, 34) = TypeDefinition.cfGetText("率額区分", mMeisaiArray(32))
    '33 : AIxx : 役務収益
    vSheet.Cells(xRow, 35) = mMeisaiArray(33)
    '34 : AJxx : 物流費区分
    vSheet.Cells(xRow, 36) = TypeDefinition.cfGetText("率額区分", mMeisaiArray(34))
    '35 : AKxx : 物流費
    vSheet.Cells(xRow, 37) = mMeisaiArray(35)
    '36 : ALxx : 売上総利益額
    vSheet.Cells(xRow, 38).Formula = "=Calculate売上総利益額($D$2, ROW())"
    '37 : AMxx : 売上総利益率
    vSheet.Cells(xRow, 39).Formula = "=Calculate売上総利益率($D$2, ROW())"
    '38 : ANxx : 限界利益額
    vSheet.Cells(xRow, 40).Formula = "=Calculate限界利益額($D$2, ROW())"
    '39 : AOxx : 限界利益率
    vSheet.Cells(xRow, 41).Formula = "=Calculate限界利益率($D$2, ROW())"
    '40 : APxx : 備考
    vSheet.Cells(xRow, 42) = mMeisaiArray(40)
    '41 : AQxx : 備考（キーワード）
    vSheet.Cells(xRow, 43) = mMeisaiArray(41)
    '42 : ARxx : 初回入庫日
    vSheet.Cells(xRow, 44) = mMeisaiArray(42)
    '43 : ASxx : 初回在庫数
    vSheet.Cells(xRow, 45) = mMeisaiArray(43)
    '44 : ATxx : 在庫先
    vSheet.Cells(xRow, 46) = mMeisaiArray(44)
    '45 : AUxx : 出庫単位
    vSheet.Cells(xRow, 47) = mMeisaiArray(45)
    '46 : AVxx : 返品可否
    vSheet.Cells(xRow, 48) = TypeDefinition.cfGetText("返品可否", mMeisaiArray(46))
    '47 : AWxx : 返品可否(コメント)
    vSheet.Cells(xRow, 49) = mMeisaiArray(47)
    '48 : AXxx : 規格書取得有無
    vSheet.Cells(xRow, 50) = TypeDefinition.cfGetText("規格書取得有無", mMeisaiArray(48))
    '49 : AYxx : 規格書取得有無(コメント)
    vSheet.Cells(xRow, 51) = mMeisaiArray(49)
    '50 : AZxx : 採用情報
    vSheet.Cells(xRow, 52) = TypeDefinition.cfGetText("採用情報", mMeisaiArray(50))
    '51 : AAxx : 採用情報（コメント）
    vSheet.Cells(xRow, 53) = mMeisaiArray(51)
    '52 : ABxx : 採用日
    vSheet.Cells(xRow, 54) = afNullToシステム日付(mMeisaiArray(52))
    vSheet.Cells(xRow, 55) = "e"
End Sub

'************************************************************************
'*  関数名    : Private Function afRemove角括弧
'*  機能概要  : 文字列から前後の角括弧を取り除いて返却する
'*  引数      : ByVal vStr : 文字列
'*  戻り値    : 角括弧除去済み文字列
'*  備考      : 片方だけならば除去しない
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Private Function afRemove角括弧(ByVal vStr As String) As String
    Dim xResult As String
    If Left(vStr, 1) = "[" And Right(vStr, 1) = "]" Then
        xResult = Mid(vStr, 2, Len(vStr) - 2)
    Else
        xResult = vStr
    End If
    afRemove角括弧 = xResult
End Function

'************************************************************************
'*  関数名    : Private Function afNullToシステム日付
'*  機能概要  : 文字列が日付型でない場合、システム日付を返却する
'*  引数      : ByVal vStr : 文字列
'*  戻り値    : 指定された文字列 or システム日付
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Private Function afNullToシステム日付(ByVal vStr As String) As String
    Dim xResult As String
    If IsDate(vStr) Then
        xResult = vStr
    Else
        xResult = Now
    End If
    'YYYY/MM/DD書式に矯正
    xResult = FormatDateTime(xResult, vbShortDate)
    afNullToシステム日付 = xResult
End Function

'************************************************************************
'*  関数名    : Public Property Get PrintFormat
'*  機能概要  : vSheetから出力用の文字列を取得する
'*  引数      : ByVal vSheet : ワークシート
'*            : ByVal vRowIdx : 明細行インデックス（0～）
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Public Property Get PrintFormat(ByVal vSheet As Worksheet, ByVal vRowIdx As Long) As String
    Dim xResult As String
    Dim xIdx As Integer
    If vRowIdx = 0 Then
        xResult = HeaderValue(vSheet, 0)
        For xIdx = 1 To C_HEADER_COLUMN_SIZE - 1
            xResult = xResult & "," & HeaderValue(vSheet, xIdx)
        Next
    Else
        xResult = """"","""","""",,"""","""","""","""","""","""","""","""","""","""","""","""","""","""","""","""","
    End If
    For xIdx = 0 To C_MEISAI_COLUMN_SIZE - 1
        xResult = xResult & "," & MeisaiValue(vSheet, vRowIdx, xIdx)
    Next

    PrintFormat = xResult
End Property

'************************************************************************
'*  関数名    : Private Property Get HeaderValue
'*  機能概要  : vSheetから明細項目を取得する
'*  引数      : ByVal vSheet : ワークシート
'*            : ByVal vColIdx : ヘッダ項目インデックス（0～）
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*            : Rev 13.10.9  No.13_017 国分(商品検索改修) 行シフト対応 by 吉村
'************************************************************************
Private Property Get HeaderValue(ByVal vSheet As Worksheet, ByVal vColIdx As Long) As Variant
    Dim TypeDefinition As New TypeDefinition
    Dim xResult
    Dim xRow As Long
    Dim xCol As Long
    xRow = C_HEADER_ROW_OFFSET + vColIdx + 1
    xCol = 4
    Select Case vColIdx
    Case 0  'D3 : 見積書削除フラグ
        If vSheet.Cells(3, xCol).Value = "1" Then
            xResult = afDecorateダブルクォート("1")
        Else
            xResult = afDecorateダブルクォート("0")
        End If
    Case 1  'D7 : 見積書番号
        If vSheet.Shapes("Option新規").OLEFormat.Object.Value = 1 Then
            If mNewCount > 0 Then
                xResult = afDecorateダブルクォート("NEW" & mNewCount)
            Else
                xResult = afDecorateダブルクォート("NEW")
            End If
            mNewCount = mNewCount + 1
        Else
            xResult = afDecorateダブルクォート(vSheet.Cells(xRow, xCol))
        End If
    Case 2  'D8 : 会計単位
        xResult = afDecorate角括弧(vSheet.Cells(xRow, xCol))
    Case 3  'D9 : 見積先
        xResult = TypeDefinition.cfGetValue("見積先", vSheet.Cells(xRow, xCol))
    Case 4  'D10 : 得意先CD
        xResult = afDecorate角括弧(vSheet.Cells(xRow, xCol))
    Case 19 'D27 : 備考（キーワード）
        xResult = afDecorateダブルクォート(vSheet.Cells(27, xCol))
    Case 20 'D28 : 発行区分
        xResult = TypeDefinition.cfGetValue("発行区分", vSheet.Cells(28, xCol))
    Case 12 'D20 : 見積者住所１（見積者住所）
        xResult = afDecorateダブルクォート(vSheet.Cells(20, xCol))
    Case 13 'D18 : 見積者住所２（見積者会社名/部署名）
        xResult = afDecorateダブルクォート(vSheet.Cells(18, xCol))
    Case 14 'D19 : 見積者名
        xResult = afDecorateダブルクォート(vSheet.Cells(19, xCol))
    Case Else
        xResult = afDecorateダブルクォート(vSheet.Cells(xRow, xCol))
    End Select
    HeaderValue = xResult
End Property

'************************************************************************
'*  関数名    : Private Property Get MeisaiValue
'*  機能概要  : vSheetから明細項目を取得する
'*  引数      : ByVal vSheet : ワークシート
'*            : ByVal vRowIdx : 明細行インデックス（0～）
'*            : ByVal vColIdx : 明細項目インデックス（0～）
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'*            : Rev 13.10.9  No.13_017 国分(商品検索改修) 列並べ替え対応 by 吉村
'************************************************************************
Private Property Get MeisaiValue(ByVal vSheet As Worksheet, ByVal vRowIdx As Long, ByVal vColIdx As Long) As Variant
    Dim TypeDefinition As New TypeDefinition
    Dim xResult
    Dim xRow As Long
    Dim xCol As Long
    xRow = C_MEISAI_ROW_OFFSET + vRowIdx + 1
    Select Case vColIdx
    Case 3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13
        '商品名称 ～ 配送形態
        xCol = C_MEISAI_COL_OFFSET + vColIdx + 1 + 2
    Case 14, 15
        'メーカーコード5 ～ メーカー表示名称6
        xCol = C_MEISAI_COL_OFFSET + vColIdx + 1 - 11
    Case Else
        xCol = C_MEISAI_COL_OFFSET + vColIdx + 1
    End Select
    Select Case vColIdx
    Case 0, 1, 2, 14, 16
        '国分商品コード(KKコード),見積先商品コード(得意先コード),JANコード,メーカーコード,仕入先コード
        xResult = afDecorate角括弧(vSheet.Cells(xRow, xCol))
    Case 3, 4, 15, 17, 40, 41, 42, 43, 44, 45, 47, 49, 51, 52
        '商品名称,規格,メーカー表示名称,仕入先表示名称
        ',備考,明細キーワード,初回入庫日,初回在庫数,在庫先,出庫単位
        ',返品可否(コメント),規格書取得有無(コメント),採用情報（コメント）,採用日
        xResult = afDecorateダブルクォート(vSheet.Cells(xRow, xCol))
    Case 6
        '単位
        xResult = TypeDefinition.cfGetValue("単位", vSheet.Cells(xRow, xCol))
    Case 7
        '温度帯
        xResult = TypeDefinition.cfGetValue("温度帯", vSheet.Cells(xRow, xCol))
    Case 9
        '賞味期間単位
        xResult = TypeDefinition.cfGetValue("賞味期間単位", vSheet.Cells(xRow, xCol))
    Case 11
        '配送ロット数単位
        xResult = TypeDefinition.cfGetValue("配送ロット数単位", vSheet.Cells(xRow, xCol))
    Case 12
        'PBNBサイン(PBサイン)
        xResult = TypeDefinition.cfGetValue("PBNBサイン", vSheet.Cells(xRow, xCol))
    Case 13
        '配送形態
        xResult = TypeDefinition.cfGetValue("配送形態", vSheet.Cells(xRow, xCol))
    Case 20, 22, 24, 26, 28, 30, 32, 34
        '仕入割戻区分,仕入条件1区分,仕入条件2区分,約定条件1区分,約定条件2区分
        ',売上割戻区分,役務収益区分,物流費区分
        xResult = TypeDefinition.cfGetValue("率額区分", vSheet.Cells(xRow, xCol))
    Case 46
        '返品可否
        xResult = TypeDefinition.cfGetValue("返品可否", vSheet.Cells(xRow, xCol))
    Case 48
        '規格書取得有無
        xResult = TypeDefinition.cfGetValue("規格書取得有無", vSheet.Cells(xRow, xCol))
    Case 50
        '採用情報
        xResult = TypeDefinition.cfGetValue("採用情報", vSheet.Cells(xRow, xCol))
    Case 10
        '配送ロット数（Numeric(9,2)→Varchar(30)）
        xResult = afDecorateダブルクォート(vSheet.Cells(xRow, xCol))
    Case 18, 19, 21, 23, 25, 27, 29, 31, 33, 35, 36, 37, 38, 39
        '金額関連項目（小数2桁有効）
        If vSheet.Cells(xRow, xCol) = "" Then
            xResult = ""
        Else
            xResult = FormatNumber(vSheet.Cells(xRow, xCol), 2, -1, 0, 0)
        End If
    Case 53
        '行終了フラグ
        xResult = afDecorateダブルクォート("e")
    Case Else
        xResult = vSheet.Cells(xRow, xCol)
    End Select
    
    MeisaiValue = xResult
End Property

'************************************************************************
'*  関数名    : Private Function afDecorate角括弧
'*  機能概要  : 文字列の前後に角括弧とダブルクォートを追加して返却する
'*  引数      : ByVal vStr : 文字列
'*  戻り値    : 装飾済み文字列
'*  備考      : 文字列が空ならばダブルクォートだけ
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Private Function afDecorate角括弧(ByVal vStr As String) As String
    Dim xResult As String
    If vStr = "" Then
        xResult = """" & vStr & """"
    Else
        xResult = """[" & vStr & "]"""
    End If
    afDecorate角括弧 = xResult
End Function

'************************************************************************
'*  関数名    : Private Function afDecorateダブルクォート
'*  機能概要  : 文字列の前後にダブルクォートを追加して返却する
'*  引数      : ByVal vStr : 文字列
'*  戻り値    : 装飾済み文字列
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Private Function afDecorateダブルクォート(ByVal vStr As String) As String
    afDecorateダブルクォート = """" & vStr & """"
End Function

'************************************************************************
'*  関数名    : Public Property Get HEADER_COLUMN_SIZE
'*  機能概要  : アップロードフォーマットにおけるヘッダ項目数
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Public Property Get HEADER_COLUMN_SIZE() As Integer
    HEADER_COLUMN_SIZE = C_HEADER_COLUMN_SIZE
End Property

'************************************************************************
'*  関数名    : Public Property Get MEISAI_COLUMN_SIZE
'*  機能概要  : アップロードフォーマットにおける明細項目数
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Public Property Get MEISAI_COLUMN_SIZE() As Integer
    MEISAI_COLUMN_SIZE = C_MEISAI_COLUMN_SIZE
End Property

'************************************************************************
'*  関数名    : Public Property Get HEADER_COLNAME
'*  機能概要  : ヘッダ項目名を返す
'*  引数      : ByVal xIdx : インデックス
'*  戻り値    : ヘッダ項目名
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Public Property Get HEADER_COLNAME(ByVal xIdx) As String
    HEADER_COLNAME = ""
    If xIdx >= 0 And xIdx <= HEADER_COLUMN_SIZE() - 1 Then
        HEADER_COLNAME = m_HEADER_COLNAME(xIdx)
    Else
        HEADER_COLNAME = ""
    End If
End Property

'************************************************************************
'*  関数名    : Public Property Get MEISAI_COLNAME
'*  機能概要  : 明細項目名を返す疑似定数としての関数
'*  引数      : ByVal xIdx : インデックス
'*  戻り値    : 明細項目名
'*  備考      :
'*  更新履歴  : Rev 12.11.29 No.12_008 国分(見積作成支援) 新規作成 by 吉村
'************************************************************************
Public Property Get MEISAI_COLNAME(ByVal xIdx) As String
    MEISAI_COLNAME = ""
    If xIdx >= 0 And xIdx <= MEISAI_COLUMN_SIZE() - 1 Then
        MEISAI_COLNAME = m_MEISAI_COLNAME(xIdx)
    Else
        MEISAI_COLNAME = ""
    End If
End Property
