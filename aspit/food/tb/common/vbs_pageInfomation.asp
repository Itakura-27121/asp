<!-- vbs_pageInfomation.asp Rev 12.3.7 -->
<%
Class PageInfomation
'************************************************************************
'*	ファイル名		: vbs_pageInfomation.asp
'*	機能概要		: ページ情報管理用クラス
'*	備考			: 連想配列の拡張のようなもの
'*					: 以下４つの関数を使用して活用する。
'*					: ・SetItem:ページ情報を設定する（1アイテム）
'*					: ・GetItem:ページ情報を取得する（1アイテム）
'*					: ・SetStringPageInfo:ページ情報の文字列表現を設定する
'*					: ・GetStringPageInfo:ページ情報の文字列表現を取得する
'*	更新履歴		: Rev 12.3.7 No.303 新勤怠管理 by 吉村
'************************************************************************
	'疑似定数
	Private G_CON_PageInfomation_DBL_QUOTE
	Private G_CON_PageInfomation_SPLIT_KEY
	Private G_CON_PageInfomation_EQUAL_KEY
	'プロパティ
	Private pDictionry
	
	Private Sub Class_Initialize
	'************************************************************************
	'*	関数名			: Private Sub Class_Initialize
	'*	機能概要		: イニシャライズ処理（生成時一度だけ呼ばれる）
	'*	引数			: 無し
	'*	備考			:
	'*	更新履歴		: Rev 12.3.7 No.303 新勤怠管理 by 吉村
	'************************************************************************
		G_CON_PageInfomation_DBL_QUOTE = "'"
		G_CON_PageInfomation_SPLIT_KEY = "'"
		G_CON_PageInfomation_EQUAL_KEY = "="
		Set pDictionry = CreateObject("Scripting.Dictionary")
	End Sub
	
	Private Sub Class_Terminate
	'************************************************************************
	'*	関数名			: Private Sub Class_Terminate
	'*	機能概要		: ターミネート処理（終了時一度だけ呼ばれる）
	'*	引数			: 無し
	'*	備考			:
	'*	更新履歴		: Rev 12.3.7 No.303 新勤怠管理 by 吉村
	'************************************************************************
		Set pDictionry = Nothing
	End Sub
	
	Public Sub SetItem(ByVal vstrKey, ByVal vstrVal)
	'************************************************************************
	'*	関数名			: Public Function SetItem
	'*	機能概要		: ページ情報を設定する
	'*	引数			: ByVal vstrKey:ページ情報のキー（'"',"'","="は禁止）
	'*	引数			: ByVal vstrVal:ページ情報の値（'"',"'"は禁止）
	'*	備考			:
	'*	更新履歴		: Rev 12.3.7 No.303 新勤怠管理 by 吉村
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
	
	Public Function GetItem(ByVal vstrKey)
	'************************************************************************
	'*	関数名			: Public Function GetItem
	'*	機能概要		: ページ情報を取得する
	'*	引数			: ByVal vstrKey:ページ情報のキー（"'","="は禁止）
	'*	戻り値			: ページ情報の値
	'*	備考			: キーが存在しない場合、空文字列
	'*	更新履歴		: Rev 12.3.7 No.303 新勤怠管理 by 吉村
	'************************************************************************
		Dim xKey
		xKey = CStr(vstrKey)
		If pDictionry.Exists(xKey) Then
			GetItem = pDictionry.Item(xKey)
		Else
			GetItem = ""
		End If
	End Function
	
	Public Sub SetStringPageInfo(ByVal vstrPageInfo)
	'************************************************************************
	'*	関数名			: Public Function SetStringPageInfo
	'*	機能概要		: ページ情報の文字列表現を元にこのPageInfomationに情報を設定する
	'*	引数			: ByVal vstrPageInfo:ページ情報の文字列表現
	'*	備考			:
	'*	更新履歴		: Rev 12.3.7 No.303 新勤怠管理 by 吉村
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
	'*	関数名			: Public Function GetStringPageInfo
	'*	機能概要		: ページ情報を文字列表現に変換して返却する
	'*	引数			: なし
	'*	戻り値			: ページ情報の文字列表現
	'*	備考			:
	'*	更新履歴		: Rev 12.3.7 No.303 新勤怠管理 by 吉村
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
%>
