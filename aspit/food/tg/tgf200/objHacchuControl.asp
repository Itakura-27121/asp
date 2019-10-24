<!-- objHacchuControl.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : objHacchuControl.asp
'*  機能概要    : [M_発注ｺﾝﾄﾛｰﾙ]の情報格納用クラスの定義asp
'*  備考        : 
'*  更新履歴    : Rev 18.9.19 No.18_048  【ウオクニ様対応含】棚卸入力画面の発注分類表示制御(s-880) 新規作成 by 藤本
'************************************************************************

Class HacchuControl
'************************************************************************
'*  クラス名    : Class HacchuControl
'*  機能概要    : [M_発注ｺﾝﾄﾛｰﾙ]の情報格納用クラス
'*  備考        : 入れ物として使用が中心のためフィールドがPublic
'*  更新履歴    : Rev 18.9.19 No.18_048  【ウオクニ様対応含】棚卸入力画面の発注分類表示制御(s-880) 新規作成 by 藤本
'************************************************************************
    Public lngKigyo                               '企業CD
    Public lngHacchuBunruiDispCtrl_Bumon          '発注分類表示制御使用ﾌﾗｸﾞ_部門（0:使用しない、1:使用する）
    Public lngHacchuBunrui_FlagNoSelect           '発注分類表示内容_選択なし(1:発注分類リストに「選択無し」を表示する)
    Public lngHacchuBunrui_EnableNotIncluded      '発注分類表示内容_未登録(1:発注分類リストに「ｵｰﾀﾞｰﾌﾞｯｸ未登録食材」を表示する)
    Public lngHacchuBunrui_EnableIncludedAny      '発注分類表示内容_全食材(1:発注分類リストに「ｵｰﾀﾞｰﾌﾞｯｸ登録済み全食材」を表示する)
    
    Sub Class_Initialize()
    '************************************************************************
    '*  関数名      : Function Class_Initialize
    '*  機能概要    : 初期化用に必須
    '************************************************************************
    End Sub
    
    Sub Class_Terminate()
    '************************************************************************
    '*  関数名      : Function Class_Terminate
    '*  機能概要    : 後処理用に必須
    '************************************************************************
    End Sub

    Public Property Get blnHacchuBunrui_FlagNoSelect()
    '************************************************************************
    '*  関数名      : Public Property Get blnHacchuBunrui_FlagNoSelect
    '*  機能概要    : [発注分類表示内容_選択なし]のboolean値取得
    '*  引数        : 無し
    '************************************************************************
        blnHacchuBunrui_FlagNoSelect = (lngHacchuBunrui_FlagNoSelect = 1)
    End Property

    Public Property Get blnHacchuBunrui_EnableIncludedAny()
    '************************************************************************
    '*  関数名      : Public Property Get blnHacchuBunrui_EnableIncludedAny
    '*  機能概要    : [発注分類表示内容_全食材]のboolean値取得
    '*  引数        : 無し
    '************************************************************************
        blnHacchuBunrui_EnableIncludedAny = (lngHacchuBunrui_EnableIncludedAny = 1)
    End Property
    
End Class
%>
