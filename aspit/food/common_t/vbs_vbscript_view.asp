<!-- Rev 16.12.19 vbs_vbscript_view.asp -->
<%
'************************************************************************
'*  モジュール名    : vbScript汎用関数（HTML用機能）
'*  機能概要        : 
'*  備考            : vbs_html.aspに入れるべきだった関数のみ追加
'*  更新履歴        : Rev 14.7.9  vbs_vbscript.aspのRev 14.6.11から分離 by 吉村
'*                  :     実装関数
'*                  :     ・cfHtmlEncode
'*                  :     ・cfCompareToChecked
'*                  :     ・cfCompareToSelected
'*                  :     ・csMakeNumberList
'*                  :     ・csMakeNumberList2
'*                  :     ・csMakeNumberListStep
'*                  :     ・csMakeTblList
'*                  :     ・csMakeTblList2
'*                  :     ・csMakeTblList3
'*                  :     ・cfVisibleHelp
'*                  :     ・cfGetHelpURL
'*                  : Rev 14.9.24  cfHtmlEncodeを修正 by 吉村
'*                  : Rev 14.12.18 以下の関数を追加 by 吉村
'*                  :     ○XSS対策関数群
'*                  :       ・cwStr
'*                  : Rev 15.1.13  以下のクラスを追加 by 吉村
'*                  :     ○画面遷移部品
'*                  :       ・PageMoveUtil
'*                  : Rev 15.8.10  cfVisibleHelpを管理者画面での呼び出しに対応 by 吉村
'*                  : Rev 16.12.19 js_common.jsの「cfCreateUploaderObj」に対応する以下の関数を追加 by 吉村
'*                  :     ○ファイルアップロード部品
'*                  :       ・csCreateUploaderHtml
'************************************************************************


'******
'*----- XSS対策関数群
'******
' cw系関数は「<%=」を書かないための関数。csWriteの略。
' フォーマット処理込みの関数が必要かは今後検討する。

Sub cwStr(ByVal vStr)
'************************************************************************
'*  関数名      : Sub cwStr
'*  機能概要    : 文字列をHTMLエンコード後画面に出力する。
'*  引数        : ByVal vStr : 文字列
'*  備考        :
'*  更新履歴    : Rev 14.12.18 新規作成 by 吉村
'************************************************************************
    Response.Write cfHtmlEncode(vStr)
End Sub

Function cfHtmlEncode(ByVal vStr)
'************************************************************************
'*  関数名      : Sub cfHtmlEncode
'*  機能概要    : 文字列をHTMLエンコードする
'*  引数        : ByVal vStr : 元文字列
'*  戻り値      : エンコード後文字列
'*  備考        : 参考：http://www.ipa.go.jp/security/awareness/vendor/programmingv1/a01_02.html
'*  更新履歴    : Rev 13.9.9   新規作成 by 吉村
'*              : Rev 14.9.24  「&#40848;（ホウ）」などを表示できるように修正 by 吉村
'************************************************************************
Dim xStr
Dim xBuf
Dim xTmp
Dim xIdx
	
On Error Resume Next
	
	If IsNull(vStr) Then
		cfHtmlEncode = ""
		Exit Function
	End If
	xStr = CStr(vStr)
	xBuf = ""
	For xIdx = 1 To Len(xStr)
		xTmp = Mid(xStr, xIdx, 1)
		Select Case xTmp
		Case "<"
			xTmp = "&lt;"
		Case ">"
			xTmp = "&gt;"
		Case "&"
			xTmp = "&amp;"
			If xIdx < Len(xStr) Then
				If Mid(xStr, xIdx + 1, 1) = "#" Then
				    xTmp = "&"
				End If
			End If
		Case """"
			xTmp = "&quot;"
		Case "'"
			xTmp = "&#39;"
		End Select
		xBuf = xBuf & xTmp
	Next
	cfHtmlEncode = xBuf
	If Err.Number<>0 Then
		cfHtmlEncode = vStr
	End If
End Function



'******
'*----- ラジオボタン、チェックボックス、セレクトボックス用
'******

Function cfCompareToChecked(vValue1, vValue2)
'************************************************************************
'*  関数名      : Function cfCompareToChecked
'*  機能概要    : 二つの値を比較して"checked"または""を返却する
'*              : ラジオボタン、チェックボックス用です
'*  引数        : vValue1:値1
'*              : vValue2:値2
'*  戻り値      : "checked"または""
'*  備考        :
'*  更新履歴    : Rev 11.5.20  新規作成 by 吉村
'************************************************************************
	cfCompareToChecked = cfIIf(CStr(vValue1) = CStr(vValue2), "checked", "")
End Function

Function cfCompareToSelected(vValue1, vValue2)
'************************************************************************
'*  関数名      : Function cfCompareToSelected
'*  機能概要    : 二つの値を比較して"selected"または""を返却する
'*              : セレクトボックスの<option>用です
'*  引数        : vValue1:値1
'*              : vValue2:値2
'*  戻り値      : "selected"または""
'*  備考        :
'*  更新履歴    : Rev 11.5.20  新規作成 by 吉村
'************************************************************************
	cfCompareToSelected = cfIIf(CStr(vValue1) = CStr(vValue2), "selected", "")
End Function



'******
'*----- セレクトボックスの<option>作成用関数群
'******

Sub csMakeNumberList(vintFrom, vintTo, vintDigit, vstrDefault, vstrblankValue)
'************************************************************************
'*  関数名      : Sub csMakeNumberList
'*  機能概要    : カレンダー向けのリスト作成処理。<option>を出力する。
'*              : 例）Call csMakeNumberList(2000, 2099, 4, xYear, "NOSELECT")
'*              : 例）Call csMakeNumberList(1, 12, 2, xMonth, "NOSELECT")
'*              : 例）Call csMakeNumberList(1, 31, 2, xDay, "NOSELECT")
'*  引数        : vintFrom：開始
'*              : vintTo：終了
'*              : vintDigit：ゼロ埋め桁数。年なら4、月・日なら2。
'*              : vstrDefault：デフォルト選択値
'*              : vstrblankValue：先頭に空白追加する場合の値。Nullならば先頭空白なし。
'*  備考        :
'*  更新履歴    : Rev 11.5.20  新規作成 by 吉村
'************************************************************************
	Call csMakeNumberListStep(vintFrom, vintTo, 1, vintDigit, vstrDefault, vstrblankValue, False)
End Sub

Sub csMakeNumberList2(vintFrom, vintTo, vintDigit, vstrDefault, vstrblankValue)
'************************************************************************
'*  関数名      : Sub csMakeNumberList2
'*  機能概要    : 時刻向けのリスト作成処理。ラベルも0埋めする。<option>を出力する。
'*              : 例）Call csMakeNumberList2(0, 23, 2, xHour, Null)
'*  引数        : vintFrom：開始
'*              : vintTo：終了
'*              : vintDigit：ゼロ埋め桁数。通常の時・分・秒なら2
'*              : vstrDefault：デフォルト選択値
'*              : vstrblankValue：先頭に空白追加する場合の値。Nullならば先頭空白なし。
'*  備考        :
'*  更新履歴    : Rev 11.5.20  新規作成 by 吉村
'************************************************************************
	Call csMakeNumberListStep(vintFrom, vintTo, 1, vintDigit, vstrDefault, vstrblankValue, True)
End Sub

Sub csMakeNumberListStep(vintFrom, vintTo, vintStep, vintDigit, vstrDefault, vstrblankValue, vblnLabelZero)
'************************************************************************
'*  関数名      : Sub csMakeNumberListStep
'*  機能概要    : 数値のリスト作成処理。<option>を出力する。
'*              : 例）Call csMakeNumberListStep(0, 45, 15, 2, xMinute, Null, True)
'*  引数        : vintFrom：開始
'*              : vintTo：終了
'*              : vintStep：カウントアップ間隔
'*              : vintDigit：ゼロ埋め桁数。年なら4、月・日なら2。
'*              : vstrDefault：デフォルト選択値
'*              : vstrblankValue：先頭に空白追加する場合の値。Nullならば先頭空白なし。
'*              : vblnLabelZero：ラベル0埋め要否
'*  備考        :
'*  更新履歴    : Rev 11.5.20  新規作成 by 吉村
'************************************************************************
Dim xIdx
Dim xValue
Dim xLabel
	If Not(IsEmpty(vstrblankValue)) And Not(IsNull(vstrblankValue)) Then
		If vstrblankValue = vstrDefault Then
			Response.Write "<option value=""" & vstrblankValue & """ selected>　</option>" & vbCrLf
		Else
			Response.Write "<option value=""" & vstrblankValue & """>　</option>" & vbCrLf
		End If
	End If
	For xIdx = vintFrom To vintTo Step vintStep
		xValue = cfZeroFill(xIdx, vintDigit)
		If vblnLabelZero Then
			xLabel = xValue
		Else
			xLabel = xIdx
		End If
		If xValue = vstrDefault Then
			Response.Write "<option value=""" & xValue & """ selected>" & xLabel & "</option>" & vbCrLf
		Else
			Response.Write "<option value=""" & xValue & """>" & xLabel & "</option>" & vbCrLf
		End If
	Next
End Sub


Sub csMakeTblList(ByVal vDataTbl(), ByVal vDataCnt, ByVal vIdxValue, ByVal vIdxText, ByVal vstrDefault)
'************************************************************************
'*  関数名      : Sub csMakeTblList
'*  機能概要    : 検索結果からのリスト作成処理。<option>を出力する。
'*              : 旧：csMultiListでは先頭項目の値がNOSELECT固定だったので。
'*  引数        : ByVal vDataTbl：検索結果データ
'*              : ByVal vDataCnt：検索結果件数
'*              : ByVal vIdxValue：検索結果データのINDEX（値用）
'*              : ByVal vIdxText：検索結果データのINDEX（テキスト用）
'*              : ByVal vstrDefault_：デフォルト選択値
'*  備考        :
'*  更新履歴    : Rev 11.11.11  新規作成 by 吉村
'************************************************************************
	Call csMakeTblList3(vDataTbl, vDataCnt, vIdxValue, vIdxText, vstrDefault, Null, Null)
End Sub

Sub csMakeTblList2(ByVal vDataTbl(), ByVal vDataCnt, ByVal vIdxValue, ByVal vIdxText, ByVal vstrDefault, _
                   ByVal vstrblankValue)
'************************************************************************
'*  関数名      : Sub csMakeTblList2
'*  機能概要    : 検索結果からのリスト作成処理。<option>を出力する。
'*              : 旧：csMultiListでは先頭項目の値がNOSELECT固定だったので。
'*  引数        : ByVal vDataTbl：検索結果データ
'*              : ByVal vDataCnt：検索結果件数
'*              : ByVal vIdxValue：検索結果データのINDEX（値用）
'*              : ByVal vIdxText：検索結果データのINDEX（テキスト用）
'*              : ByVal vstrDefault_：デフォルト選択値
'*              : ByVal vstrblankValue：先頭に空白追加する場合の値。Nullならば先頭空白なし。
'*  備考        :
'*  更新履歴    : Rev 11.11.11  新規作成 by 吉村
'************************************************************************
	Call csMakeTblList3(vDataTbl, vDataCnt, vIdxValue, vIdxText, vstrDefault, vstrblankValue, Null)
End Sub

Sub csMakeTblList3(ByVal vDataTbl(), ByVal vDataCnt, ByVal vIdxValue, ByVal vIdxText, ByVal vstrDefault, _
                   ByVal vstrblankValue, ByVal vstrblankText)
'************************************************************************
'*  関数名      : Sub csMakeTblList3
'*  機能概要    : 検索結果からのリスト作成処理。<option>を出力する。
'*              : 旧：csMultiListでは先頭項目の値がNOSELECT固定だったので。
'*  引数        : ByVal vDataTbl：検索結果データ
'*              : ByVal vDataCnt：検索結果件数
'*              : ByVal vIdxValue：検索結果データのINDEX（値用）
'*              : ByVal vIdxText：検索結果データのINDEX（テキスト用）
'*              : ByVal vstrDefault_：デフォルト選択値
'*              : ByVal vstrblankValue：先頭に空白追加する場合の値。Nullならば先頭空白なし。
'*              : ByVal vstrblankText：先頭追加をに空白以外とする場合のテキスト。Nullならば空白。
'*  備考        : 
'*  更新履歴    : Rev 11.11.11 新規作成 by 吉村
'*              : Rev 13.9.9   HTMLエンコード処理を追加 by 吉村
'************************************************************************
Dim xIdx
Dim xValue
Dim xLabel
Dim xstrDefault
Dim xstrValue
	If IsNull(vstrDefault) Then
		xstrDefault = ""
	Else
		xstrDefault = CStr(vstrDefault)
	End If
	If Not(IsEmpty(vstrblankValue)) And Not(IsNull(vstrblankValue)) Then
		If IsNull(vstrblankText) Then
			xLabel = "　"
		Else
			xLabel = vstrblankText
		End If
		If CStr(vstrblankValue) = xstrDefault Then
			Response.Write "<option value=""" & vstrblankValue & """ selected>" & xLabel & "</option>" & vbCrLf
		Else
			Response.Write "<option value=""" & vstrblankValue & """>" & xLabel & "</option>" & vbCrLf
		End If
	End If
	If vDataCnt > 0 Then
		For xIdx = 0 To UBound(vDataTbl, 2)
			xValue = vDataTbl(vIdxValue, xIdx)
			xLabel = cfHtmlEncode(vDataTbl(vIdxText, xIdx))
			If IsNull(xValue) Then
				xstrValue = ""
			Else
				xstrValue = CStr(xValue)
			End If
			If xstrValue = xstrDefault Then
				Response.Write "<option value=""" & xValue & """ selected>" & xLabel & "</option>" & vbCrLf
			Else
				Response.Write "<option value=""" & xValue & """>" & xLabel & "</option>" & vbCrLf
			End If
		Next
	End If
End Sub



'******
'*----- 画面遷移部品
'******

Class PageMoveUtil
'************************************************************************
'*  クラス名    : Class PageMoveUtil
'*  機能概要    : ページ情報管理用クラス
'*  備考        : 連想配列の拡張のようなもの
'*              : 以下４つの関数を使用して活用する。
'*              : ・SetItem:ページ情報を設定する（1アイテム）
'*              : ・GetItem:ページ情報を取得する（1アイテム）
'*              : ・SetStringPageInfo:ページ情報の文字列表現を設定する
'*              : ・GetStringPageInfo:ページ情報の文字列表現を取得する
'*              : 以下はSetItemの派生関数。
'*              :   ・SetBoolItem
'*              : 以下の６つはGetItemの派生関数。
'*              :   ・GetStrNullToDefault
'*              :   ・GetBool
'*              :   ・GetBoolNullToDefault
'*              :   ・GetInt
'*              :   ・GetLng
'*              :   ・GetCur
'*              : ※tb/common/vbs_pageInfomation.asp の汎用化・派生関数追加版
'*  更新履歴    : Rev 15.1.13  No.14_003 勤怠シフト改修・５次 新規作成 by 吉村
'************************************************************************
    '疑似定数
    Private G_CON_PageInfomation_DBL_QUOTE
    Private G_CON_PageInfomation_SPLIT_KEY
    Private G_CON_PageInfomation_EQUAL_KEY
    'プロパティ
    Private pDictionry
    
    Private Sub Class_Initialize
    '************************************************************************
    '*  関数名      : Private Sub Class_Initialize
    '*  機能概要    : イニシャライズ処理（生成時一度だけ呼ばれる）
    '*  引数        : 無し
    '*  備考        :
    '*  更新履歴    : Rev 15.1.13  No.14_003 勤怠シフト改修・５次 新規作成 by 吉村
    '************************************************************************
        G_CON_PageInfomation_DBL_QUOTE = """"
        G_CON_PageInfomation_SPLIT_KEY = "'"
        G_CON_PageInfomation_EQUAL_KEY = "="
        Set pDictionry = CreateObject("Scripting.Dictionary")
    End Sub
    
    Private Sub Class_Terminate
    '************************************************************************
    '*  関数名      : Private Sub Class_Terminate
    '*  機能概要    : ターミネート処理（終了時一度だけ呼ばれる）
    '*  引数        : 無し
    '*  備考        :
    '*  更新履歴    : Rev 15.1.13  No.14_003 勤怠シフト改修・５次 新規作成 by 吉村
	'************************************************************************
        Set pDictionry = Nothing
    End Sub
    
    Public Sub SetItem(ByVal vstrKey, ByVal vstrVal)
    '************************************************************************
    '*  関数名      : Public Function SetItem
    '*  機能概要    : ページ情報を設定する
    '*  引数        : ByVal vstrKey:ページ情報のキー（'"',"'","="は禁止）
    '*              : ByVal vstrVal:ページ情報の値（'"',"'"は禁止）
    '*  備考        :
    '*  更新履歴    : Rev 15.1.13  No.14_003 勤怠シフト改修・５次 新規作成 by 吉村
    '************************************************************************
        Dim xKey
        Dim xVal
        Dim xPos
        xKey = CStr(vstrKey)
        xVal = CStr(vstrVal)
        xPos = InStr(1, xKey, G_CON_PageInfomation_DBL_QUOTE, 0)
        Response.Write "<!--xKey=" & xKey & ",xVal=" & xVal & ",xPos=" & xPos & "-->"
        If ISNULL(xPos) Or xPos > 0 Then
            Exit Sub
        End IF
        xPos = InStr(1, xKey, G_CON_PageInfomation_SPLIT_KEY, 0)
        If ISNULL(xPos) Or xPos > 0 Then
            Exit Sub
        End IF
        xPos = InStr(1, xKey, G_CON_PageInfomation_EQUAL_KEY, 0) 
        If ISNULL(xPos) Or xPos > 0 Then
            Exit Sub
        End IF
        xPos = InStr(1, xVal, G_CON_PageInfomation_DBL_QUOTE, 0)
        If ISNULL(xPos) Or xPos > 0 Then
            Exit Sub
        End IF
        xPos = InStr(1, xVal, G_CON_PageInfomation_SPLIT_KEY, 0) 
        If ISNULL(xPos) Or xPos > 0 Then
            Exit Sub
        End IF
        'チェックOKならセットする
        If pDictionry.Exists(xKey) Then
            pDictionry.Item(xKey) = xVal
        Else
            pDictionry.Add xKey, xVal
        End If
    End Sub
    
    Public Sub SetBoolItem(ByVal vstrKey, ByVal vblnVal)
    '************************************************************************
    '*  関数名      : Public Function SetBoolItem
    '*  機能概要    : ページ情報を設定する
    '*  引数        : ByVal vstrKey:ページ情報のキー（'"',"'","="は禁止）
    '*              : ByVal vblnVal:ページ情報の値（True or False）
    '*  備考        :
    '*  更新履歴    : Rev 15.1.13  No.14_003 勤怠シフト改修・５次 新規作成 by 吉村
    '************************************************************************
        Call SetItem(vstrKey, cfIIf(vblnVal, 1, 0))
    End Sub
    
    Public Function GetItem(ByVal vstrKey)
    '************************************************************************
    '*  関数名      : Public Function GetItem
    '*  機能概要    : ページ情報を取得する
    '*  引数        : ByVal vstrKey:ページ情報のキー（"'","="は禁止）
    '*  戻り値      : ページ情報の値
    '*  備考        : キーが存在しない場合、空文字列
    '*  更新履歴    : Rev 15.1.13  No.14_003 勤怠シフト改修・５次 新規作成 by 吉村
    '************************************************************************
        Dim xKey
        xKey = CStr(vstrKey)
        If pDictionry.Exists(xKey) Then
            GetItem = pDictionry.Item(xKey)
        Else
            GetItem = ""
        End If
    End Function
    
    Public Function GetStrNullToDefault(ByVal vstrKey, ByVal vDefault)
    '************************************************************************
    '*  関数名      : Public Function GetStrNullToDefault
    '*  機能概要    : ページ情報を取得する
    '*  引数        : ByVal vstrKey  : ページ情報のキー（"'","="は禁止）
    '*              : ByVal vDefault : デフォルト値
    '*  戻り値      : ページ情報の値、またはvDefault
    '*  備考        : 
    '*  更新履歴    : Rev 15.1.13  No.14_003 勤怠シフト改修・５次 新規作成 by 吉村
    '************************************************************************
        GetStrNullToDefault = cfNullToDefault(GetItem(vstrKey), vDefault)
    End Function
    
    Public Function GetBool(ByVal vName)
    '************************************************************************
    '*  関数名      : Public Function GetBool
    '*  機能概要    : 値の取得（Bool型）
    '*  引数        : ByVal vName    : Request名(IN)
    '*  戻り値      : ページ情報の値＝"1"の場合True
    '*  更新履歴    : Rev 15.1.13  No.14_003 勤怠シフト改修・５次 新規作成 by 吉村
    '************************************************************************
        GetBool = (GetItem(vstrKey) = "1")
    End Function
    
    Public Function GetBoolNullToDefault(ByVal vstrKey, ByVal vDefault)
    '************************************************************************
    '*  関数名      : Public Function GetBoolNullToDefault
    '*  機能概要    : ページ情報を取得する（Bool型）
    '*  引数        : ByVal vstrKey  : ページ情報のキー（"'","="は禁止）
    '*              : ByVal vDefault : デフォルト値
    '*  戻り値      : (キー存在時)ページ情報の値＝"1"の場合True、ページ情報の値≠"1"の場合False、キーが存在しない場合:vDefault
    '*  備考        : 
    '*  更新履歴    : Rev 15.1.13  No.14_003 勤怠シフト改修・５次 新規作成 by 吉村
    '************************************************************************
        If pDictionry.Exists(CStr(vstrKey)) Then
            GetBoolNullToDefault = (GetItem(vstrKey) = "1")
        Else
            GetBoolNullToDefault = CBool(vDefault)
        End If
    End Function
    
    Public Function GetInt(ByVal vstrKey, ByVal vDefault)
    '************************************************************************
    '*  関数名      : Public Function GetInt
    '*  機能概要    : ページ情報を取得する（Int型）
    '*  引数        : ByVal vstrKey  : ページ情報のキー（"'","="は禁止）
    '*              : ByVal vDefault : デフォルト値
    '*  戻り値      : ページ情報の値、またはvDefault
    '*  備考        : 
    '*  更新履歴    : Rev 15.1.13  No.14_003 勤怠シフト改修・５次 新規作成 by 吉村
    '************************************************************************
        GetInt = cfTryCInt(GetItem(vstrKey), vDefault)
    End Function
    
    Public Function GetLng(ByVal vstrKey, ByVal vDefault)
    '************************************************************************
    '*  関数名      : Public Function GetLng
    '*  機能概要    : ページ情報を取得する（Lng型）
    '*  引数        : ByVal vstrKey  : ページ情報のキー（"'","="は禁止）
    '*              : ByVal vDefault : デフォルト値
    '*  戻り値      : ページ情報の値、またはvDefault
    '*  備考        : 
    '*  更新履歴    : Rev 15.1.13  No.14_003 勤怠シフト改修・５次 新規作成 by 吉村
    '************************************************************************
        GetLng = cfTryCLng(GetItem(vstrKey), vDefault)
    End Function
    
    Public Function GetCur(ByVal vstrKey, ByVal vDefault)
    '************************************************************************
    '*  関数名      : Public Function GetCur
    '*  機能概要    : ページ情報を取得する（Cur型）
    '*  引数        : ByVal vstrKey  : ページ情報のキー（"'","="は禁止）
    '*              : ByVal vDefault : デフォルト値
    '*  戻り値      : ページ情報の値、またはvDefault
    '*  備考        : 
    '*  更新履歴    : Rev 15.1.13  No.14_003 勤怠シフト改修・５次 新規作成 by 吉村
    '************************************************************************
        GetCur = cfTryCCur(GetItem(vstrKey), vDefault)
    End Function
    
    Public Sub SetStringPageInfo(ByVal vstrPageInfo)
    '************************************************************************
    '*  関数名      : Public Function SetStringPageInfo
    '*  機能概要    : ページ情報の文字列表現を元にこのPageInfomationに情報を設定する
    '*  引数        : ByVal vstrPageInfo:ページ情報の文字列表現
    '*  備考        :
    '*  更新履歴    : Rev 15.1.13  No.14_003 勤怠シフト改修・５次 新規作成 by 吉村
    '************************************************************************
        Dim xArray
        Dim xCount
        Dim xIdx
        Dim xTmp
        Dim xPos
        Dim xKey
        Dim xVal
        
        On Error Resume Next
        xArray = Split(vstrPageInfo, G_CON_PageInfomation_SPLIT_KEY)
        xCount = UBound(xArray) + 1
        If Err.Number = 0 Then
            pDictionry.RemoveAll()
            If xCount > 0 Then
                For xIdx = 0 To xCount - 1
                    xTmp = xArray(xIdx)
                    xPos = InStr(1, xTmp, G_CON_PageInfomation_EQUAL_KEY, 0)
                    If xPos > 0 Then
                        xKey = Left(xTmp, xPos - 1)
                        xVal = Mid(xTmp, xPos + 1)
                        pDictionry.Add xKey, xVal
                    End If
                Next
            End If
        End If
    End Sub
    
    Public Function GetStringPageInfo()
    '************************************************************************
    '*  関数名      : Public Function GetStringPageInfo
    '*  機能概要    : ページ情報を文字列表現に変換して返却する
    '*  引数        : なし
    '*  戻り値      : ページ情報の文字列表現
    '*  備考        :
    '*  更新履歴    : Rev 15.1.13  No.14_003 勤怠シフト改修・５次 新規作成 by 吉村
    '************************************************************************
        Dim xKeys
        Dim xBuf
        Dim xIdx
        
        xBuf = ""
        If pDictionry.Count > 0 Then
            xKeys = pDictionry.Keys
            For xIdx = 0 To pDictionry.Count - 1
                If xIdx > 0 Then
                    xBuf = xBuf & G_CON_PageInfomation_SPLIT_KEY
                End If
                xBuf = xBuf & xKeys(xIdx) & G_CON_PageInfomation_EQUAL_KEY & pDictionry.Item(xKeys(xIdx))
            Next
        End If
        '結果返却
        GetStringPageInfo = xBuf
    End Function
    
End Class



'******
'*----- vbs_html.aspで使用している関数
'******

Function cfVisibleHelp(ByVal vSystemId)
'************************************************************************
'*  関数名      : Function cfVisibleHelp
'*  機能概要    : ヘルプボタンの表示可否を判定して取得する
'*  引数        : vSystemId：ｼｽﾃﾑID（vbs_const.aspの定数）
'*  戻り値      : ヘルプボタンの表示可否
'*  備考        :
'*  更新履歴    : Rev 11.6.27  新規作成 by 吉村
'*              : Rev 11.8.9   ｼﾝｸﾞﾙｻｲﾝｵﾝの場合ﾍﾙﾌﾟ非表示 by 鈴木
'*              : Rev 13.6.17  パラメータ化クエリ対応 by 吉村
'*              : Rev 15.8.10  管理者画面での呼び出し（Session("wk_ComCd")なし）に対応 by 吉村
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xValue
	
	cfVisibleHelp = False
	
	If cfConnectDatabase Then
		
		'シングルサインオンか確認
		'If Trim(CStr(Session("SSOLogonID"))) <> "" Then
		'	Exit Function
		'End If
		
		'SQL文
		Set xParameterList = New ParameterList
		xSql = "SELECT"
		xSql = xSql & " ﾍﾙﾌﾟ表示区分"
		xSql = xSql & " FROM M_環境設定_ﾎﾟｰﾀﾙ_基本設定"
		xSql = xSql & " WHERE ｼｽﾃﾑID = ?"
		Call xParameterList.AddNumeric(vSystemId, 2, 0)			'ｼｽﾃﾑID：Numeric(2, 0)
		If Trim(CStr(Session("wk_ComType"))) = "2" Or Trim(CStr(Session("wk_ComType"))) = "6" Then
			xSql = xSql & " AND 利用者区分 = ?"
			Call xParameterList.AddNumeric(Trim(CStr(Session("wk_ComType"))), 1, 0)		'利用者区分：Numeric(1, 0)
		Else
			xSql = xSql & " AND 利用者区分 = 3"
		End If
		xSql = xSql & " AND 企業CD = ?"
		If CStr(Session("wk_ComCd")) = "" Then
			Call xParameterList.AddNumeric(Trim(CStr(Session("ComCd"))), 8, 0)			'企業CD：Numeric(8, 0)
		Else
			Call xParameterList.AddNumeric(Trim(CStr(Session("wk_ComCd"))), 8, 0)		'企業CD：Numeric(8, 0)
		End If
		
		Select Case cfGetSearchData_Param(xSql, xParameterList, xValue, "cfVisibleHelp(vbs_vbscript_view.asp)", SESSION("PROCID"), False)
		Case SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			cfVisibleHelp = True
		Case Else
			'SQL_SUCCESS
			If CInt(xValue) = 1 Then
				cfVisibleHelp = True
			End If
		End Select
		
		Call cfCloseDatabase
	Else
		Call csOutputLogTxt(err.number, "cfVisibleHelp(vbs_vbscript_view.asp):" & err.Description & "DB接続エラー", "Error", SESSION("PROCID"))
	End If
	
End Function

Function cfGetHelpURL()
'************************************************************************
'*  関数名      : Function cfGetHelpURL
'*  機能概要    : ヘルプファイルのURLを取得する
'*  引数        : なし
'*  戻り値      : ヘルプファイルのURL
'*  備考        : こちらは既存互換。
'*              : 共通部品内もtbf230等もcfGetHelpURLByProcIdを使うように改修。
'*  更新履歴    : Rev 11.4.28  新規作成 by 吉村
'*              : Rev 15.6.22  デバイス判定対応 cfGetHelpURLByProcIdを呼ぶように修正 by 吉村
'************************************************************************
	cfGetHelpURL = cfGetHelpURLByProcId(SESSION("PROCID"))
End Function

Function cfGetHelpURLByProcId(ByVal vProcId)
'************************************************************************
'*  関数名      : Function cfGetHelpURLByProcId
'*  機能概要    : ヘルプファイルのURLを取得する
'*  引数        : ByVal vProcId : プログラムID
'*  戻り値      : ヘルプファイルのURL
'*  備考        :
'*  更新履歴    : Rev 15.6.22  デバイス判定対応 新規作成 by 吉村
'************************************************************************
Dim xComType
Dim xParent
Dim xUrl
Dim xMapPath
Dim objFSO
	xComType = SESSION("wk_ComType")
	xParent = LCase(Left(vProcId, 2))
	xUrl = "../../../food/common_t/help/" & xParent & "/" & xComType & "/" & vProcId & ".pdf"
	
On Error Resume Next
	
	Set objFSO = CreateObject("Scripting.FileSystemObject")
	
	xMapPath = Server.MapPath(xUrl)
	If objFSO.FileExists(xMapPath) Then
		cfGetHelpURLByProcId = xUrl
	Else
		cfGetHelpURLByProcId = "../../../food/common_t/help/default.asp"
	End If
	
	Set objFSO = Nothing
End Function



'******
'*----- ファイルアップロード部品
'******

Sub csCreateUploaderHtml(ByVal vstrIdPrefix, ByVal vblnShowDropArea, ByVal vblnShowFileButton, ByVal vlngWidth, ByVal vlngHeight)
'************************************************************************
'*  関数名      : Sub csCreateUploaderHtml
'*  機能概要    : ファイルアップロード用のHTML領域を出力する
'*  引数        : ByVal vstrIdPrefix       : HTMLの識別用IDのプレフィックス
'*              : ByVal vblnShowDropArea   : ドロップ先領域の表示非表示
'*              : ByVal vblnShowFileButton : ファイル参照の表示非表示
'*              : ByVal vlngWidth          : ドロップ先領域の幅
'*              : ByVal vlngHeight         : ドロップ先領域の高さ
'*  備考        :
'*  更新履歴    : Rev 16.12.19 新規作成 by 吉村
'************************************************************************
Dim xMessage
    If vblnShowDropArea Then
        If vblnShowFileButton Then
            xMessage = "↓アップロードしたいファイルをここにドロップ、または参照ボタンからファイルを追加してください。"
        Else
            xMessage = "↓アップロードしたいファイルをここにドロップしてください。"
        End If
    Else
        If vblnShowFileButton Then
            xMessage = "参照ボタンからファイルを追加してください。"
        Else
            Exit Sub
        End If
    End If
    If vlngWidth < 25 Then
        vlngWidth = 25
    End If
    If vlngHeight < 25 Then
        vlngHeight = 25
    End If
%>
<div id="<% cwStr(vstrIdPrefix & "_Area") %>" style="padding: 5px;">
    <% cwStr(xMessage) %><br>
    <% If vblnShowDropArea Then %>
    <div id="<% cwStr(vstrIdPrefix & "_Drop") %>" style="width:<% cwStr(vlngWidth) %>px; height:<% cwStr(vlngHeight) %>px; border: 1px solid gray; background-color:white;">
        <img id="<% cwStr(vstrIdPrefix & "_Image") %>" src="" alt="" title="" />
    </div>
    <canvas id="<% cwStr(vstrIdPrefix & "_Canvas") %>" style="display:none;"></canvas>
    <% End If %>
    <% If vblnShowFileButton Then %>
    <span id="<% cwStr(vstrIdPrefix & "_File") %>"><input type="file" style="width:<% cwStr(vlngWidth) %>px" /></span>
    <% End If %>
    <input type="hidden" id="<% cwStr(vstrIdPrefix & "_ShowDropArea") %>" value="<% cwStr(vblnShowDropArea) %>">
    <input type="hidden" id="<% cwStr(vstrIdPrefix & "_ShowFileButton") %>" value="<% cwStr(vblnShowFileButton) %>">
    <input type="hidden" id="<% cwStr(vstrIdPrefix & "_Width") %>" value="<% cwStr(vlngWidth) %>">
    <input type="hidden" id="<% cwStr(vstrIdPrefix & "_Height") %>" value="<% cwStr(vlngHeight) %>">
    <div id="<% cwStr(vstrIdPrefix & "_FileInfo") %>">&nbsp;</div>
</div>
<%
End Sub
%>
