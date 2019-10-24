<!-- apcommon.asp -->
<%
'************************************************************************
'*  ファイル名      : apcommon.asp
'*  版数            : 001
'*  機能概要        : GSF210用共用vbScript関数ASP
'*  備考            :
'*  更新履歴        : 2010/06/11 Rev 10.6.11 新規登録 by oisi
'*                  : Rev 13.1.29 納品先追加対応(広島駅弁当) by 福岡
'************************************************************************
Const GSF210_DEBUG = False	'デバッグ機能有効フラグ
Const USE_TIMER = False	'性能調査有効フラグ

Const NOSELECT_VALUE = "NOSELECT"
Const NOSELECT_NAME = "選択なし"
Const JIKIGYO_NAME = "（自企業）"

'Add -S- Rev 13.1.29 Fukuoka
Dim apLoadAlias
	apLoadAlias = LOAD_ALIAS_EKIBEN
'Add -E- Rev 13.1.29 Fukuoka

Dim apComType	'ComType(ログイン情報 3:本部,4:店舗)
	apComType = CInt(Session("wk_ComType"))

Function afGetMessage(apintMsgCd)
'************************************************************************
'*  関数名      : afGetMessage()
'*  版数        : 001
'*  機能概要    : asDisplayMsg用のメッセージを返却する
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : asDisplayMsg用のメッセージ
'*  備考        :
'*  更新履歴    : 2006/09/14 Ver 6.9.14 FC対応＆店舗利用対応  by T.Yoshimura
'************************************************************************
	Select Case apintMsgCd
	Case 1
		afGetMessage="企業マスタにデータがありません"
	Case 2
		afGetMessage="店舗マスタにデータがありません"
	Case 3
		afGetMessage="地区マスタにデータがありません"
	Case 4
		afGetMessage="業態マスタにデータがありません"
	Case 5
		afGetMessage="科目マスタにデータがありません"
	Case 6
		afGetMessage="大分類マスタにデータがありません"
	Case 7
		afGetMessage="店舗仕入先マスタにデータがありません"
	Case 200
		afGetMessage = "データベース接続エラー<br>(管理者に問い合わせてください)"
	Case else
		If (apintMsgCd >= 1000 And apintMsgCd < 2000) Then
			afGetMessage = "データベースエラー<br>(管理者に問い合わせてください)"
		ElseIf  (apintMsgCd >= 2000 And apintMsgCd < 3000) Then
			afGetMessage = "検索結果がありませんでした。"
		ElseIf  (apintMsgCd >= 3000 And apintMsgCd < 4000) Then
			afGetMessage = "ユーザによりデータが削除されています。<BR>検索をやり直してください。"
		Else
			afGetMessage = "エラー(" & apintMsgCd & ")<br>(管理者に問い合わせてください)"
		End If
	End Select
End Function

Function afIsHonbuUser()
'************************************************************************
'*  関数名      : afIsHonbuUser()
'*  機能概要    : 本部ユーザか否かを判定する
'*  戻り値      : True:本部ユーザ、False:本部ユーザでない
'************************************************************************
	If apComType=3 Then
		afIsHonbuUser = True
	Else
		afIsHonbuUser = False
	End If
End Function

Function afIsTenpoUser()
'************************************************************************
'*  関数名      : afIsTenpoUser()
'*  機能概要    : 店舗ユーザか否かを判定する
'*  戻り値      : True:店舗ユーザ、False:店舗ユーザでない
'************************************************************************
	If apComType=4 Then
		afIsTenpoUser = True
	Else
		afIsTenpoUser = False
	End If
End Function

Function afIsDebug()
'************************************************************************
'*  関数名      : afIsDebug()
'*  機能概要    : デバッグ判定用関数（定数名はソースに見せない）
'*  戻り値      : True:デバッグ有効、False:デバッグ無効
'************************************************************************
	If GSF210_DEBUG Then
		afIsDebug = True
	Else
		afIsDebug = False
	End If
End Function

Function afNotDebug()
'************************************************************************
'*  関数名      : afNotDebug()
'*  機能概要    : afIsDebugの逆
'*  戻り値      : True:デバッグ無効、False:デバッグ有効
'************************************************************************
	If GSF210_DEBUG Then
		afNotDebug = False
	Else
		afNotDebug = True
	End If
End Function


Function afGetRequestInt(xRequestKey, xMinInt, xMaxInt)
'************************************************************************
'*  関数名      : afGetRequestInt()
'*  機能概要    : RequestからのInt値返却
'*  引数        : xRequestKey:キー
'*              : xMinInt:最小値
'*              : xMaxInt:最大値
'*  戻り値      : RequestのInt値
'*  備考        : キー未指定、非数値、範囲外の場合エラー
'************************************************************************
Dim xInt
	If IsNumeric(Request(xRequestKey)) Then
		xInt = CInt(Request(xRequestKey))
		If IsNumeric(Request(xMinInt)) Then
			If xInt < xMinInt Then
				Err.Number = 99
				Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
			End If
		End If
		If IsNumeric(Request(xMaxInt)) Then
			If xInt > xMaxInt Then
				Err.Number = 99
				Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
			End If
		End If
		afGetRequestInt = xInt
	Else
		Err.Number = 99
		Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
	End If
End Function

Function afGetRequestLng(xRequestKey)
'************************************************************************
'*  関数名      : afGetRequestLng()
'*  機能概要    : RequestからのLong値返却
'*  引数        : xRequestKey:キー
'*  戻り値      : RequestのLong値
'*  備考        : キー未指定、非数値の場合エラー
'************************************************************************
	If IsNumeric(Request(xRequestKey)) Then
		afGetRequestLng = CLng(Request(xRequestKey))
	Else
		Err.Number = 99
		Err.Description = Err.Description & " " & xRequestKey & "=" & Request(xRequestKey)
	End If
End Function


function afIIf(expr, truepart, falsepart)
'************************************************************************
'*  関数名      : afIIf()
'*  版数        : 001
'*  機能概要    : いわゆるIIf関数のようなもの
'*  引数        : expr:評価式
'*              : truepart:expr=Trueの場合の値
'*              : falsepart:expr=Falseの場合の値
'*  戻り値      : truepart or falsepart
'*  備考        :
'*  更新履歴    : 2006/07/26 Ver 6.7.26 新規作成  by by T.Yoshimura
'************************************************************************
	if expr = True then
		afIIf = truepart
	else
		afIIf = falsepart
	end if
end function


Sub asHTMLComment(xMsg)
'************************************************************************
'*  関数名      : asHTMLComment()
'*  機能概要    : HTMLコメント出力
'*  引数        : xMsg:メッセージ文字列
'*  戻り値      : 無し
'************************************************************************
	Response.Write vbCRLF & "<!--" & xMsg & "-->"
End Sub
Sub asHTMLDEBUGComment(xMsg)
'************************************************************************
'*  関数名      : asHTMLDEBUGComment()
'*  機能概要    : HTMLコメント出力（デバッグ時のみ有効）
'*  引数        : xMsg:メッセージ文字列
'*  戻り値      : 無し
'************************************************************************
	If afIsDebug() Then
		Response.Write vbCRLF & "<!--" & xMsg & "-->"
	End If
End Sub
Sub asHTMLDEBUGtextarea(xTitle, xMsg, xcols, xrows, xEnd)
'************************************************************************
'*  関数名      : asHTMLDEBUGtextarea()
'*  機能概要    : テキストエリア出力（デバッグ時のみ有効）
'*  引数        : xTitle:タイトル文字列
'*              : xMsg:メッセージ文字列
'*              : xcols:列数
'*              : xrows:行数
'*              : xEnd:処理中断フラグ
'*  戻り値      : 無し
'************************************************************************
	If afIsDebug() Then
		Response.Write vbCRLF & xTitle &"<textarea name=""debug"" cols=""" & xcols & """ rows=""" & xrows & """>"
		Response.Write xMsg
		Response.Write "</textarea>"
		If xEnd Then
			Response.End
		End If
	End If
End Sub

'************************************************************************
'*  関数名      : asTimerHtmlCommentStart()
'*  関数名      : asTimeCheckPoint(apMsg)
'*  関数名      : asTimerHtmlCommentEnd()
'*  機能概要    : 性能調査用
'************************************************************************
Dim agTimerFirst	'処理開始基点秒数
Dim agBuffer		'文字列バッファ
Sub asTimerHtmlCommentStart
	If USE_TIMER Then
		agTimerFirst = Timer
		agBuffer = vbCRLF & "<!-- Timer : 計測START -->"
	End If
End Sub
Sub asTimeCheckPoint(apMsg)
Dim apTime
	If USE_TIMER Then
		apTime = Timer - agTimerFirst
		agBuffer = agBuffer & vbCRLF & "<!-- Timer : " & Right("         " & FormatNumber(apTime,2),9) & " : " & apMsg & " -->"
	End If
End Sub
Sub asTimerHtmlCommentEnd
	If USE_TIMER Then
		agBuffer = agBuffer & vbCRLF & "<!-- Timer : 計測END -->" & vbCRLF
		Response.Write agBuffer
	End If
End Sub

Sub csMakeList2(ByVal apvalTblData(), _
				ByVal apintValIdx,ByVal apintDispIdx, _
				ByVal apstrSelValue,ByVal apbolNoSelect,ByVal aplngJisha, _
				ByVal apintRecCnt,ByVal apintTab)
'************************************************************************
'*  関数名      : Sub csMakeList2()
'*  版数        : 001
'*  機能概要    : リストボックス作成関数
'*  引数        : ByVal apvalTblData()  リストボックス格納配列名    
'*              : ByVal apintValIdx     リストボックスVALUE値テーブル指定添え字
'*              : ByVal apintDispIdx    リストボックス表示項目テーブル添え字
'*              : ByVal apstrSelValue   リストボックス初期選択行VALUE値
'*              : ByVal apbolNoSelect   TRUE=「選択無し」表示あり,FALSE=「選択無し」表示無し
'*              : ByVal aplngJisha      NULL以外=「（自社）」表示あり,NULL=「（自社）」表示無し
'*              : ByVal apintRecCnt     取得レコード件数
'*              : ByVal apintTab        タブ数
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : 2006/09/14 Ver 6.9.14 版数を001とする  by T.Yoshimura
'************************************************************************
DIM apintIdx	'繰り返し処理用添え字
Dim apstrHTML	'HTML文格納変数
Dim xIdx
Dim xstrTab
	
	xstrTab = ""
	If apintTab > 0 Then
		For xIdx = 1 To apintTab
			xstrTab = xstrTab & vbTab
		Next
	End If
	
	If apbolNoSelect Then
		'「選択無し」表示あり
		If apstrSelValue="NOSELECT" Then
			Response.Write xstrTab & "<OPTION VALUE=" & NOSELECT_VALUE & " selected>" & NOSELECT_NAME & "</OPTION>" & vbCRLF
		Else
			Response.Write xstrTab & "<OPTION VALUE=" & NOSELECT_VALUE & ">" & NOSELECT_NAME & "</OPTION>" & vbCRLF
		End If
	End If
	If Not(IsNull(aplngJisha)) Then
		'「（自社）」表示あり
		If apstrSelValue=aplngJisha Then
			Response.Write xstrTab & "<OPTION VALUE=" & aplngJisha & " selected>" & JIKIGYO_NAME & "</OPTION>" & vbCRLF
		Else
			Response.Write xstrTab & "<OPTION VALUE=" & aplngJisha & ">" & JIKIGYO_NAME & "</OPTION>" & vbCRLF
		End If
	End If
	
	If apintRecCnt = 0 Then
		'取得レコード件数が0(配列にデータが無い)の時処理を中断
		Exit Sub
	End If
	
	apintIdx = 0
	Do until apintIdx > ubound(apvalTblData,2)
		
		apstrHTML = xstrTab & "<OPTION VALUE=" & apvalTblData(apintValIdx,apintIdx)
		
		'選択行のVALUE値が設定してある場合、その行を選択行にする。
		'NULL値の場合は選択行は先頭行となる。
		If IsNull(apstrSelValue) Then
			apstrHTML = apstrHTML &  ">"
		ElseIf CStr(apstrSelValue) = CStr(apvalTblData(apintValIdx,apintIdx)) Then
			apstrHTML = apstrHTML &  " SELECTED>"
		Else
			apstrHTML = apstrHTML &  ">"
		End If
		apstrHTML = apstrHTML & apvalTblData(apintDispIdx,apintIdx) & "</OPTION>" & vbCRLF
		Response.Write apstrHTML
		apintIdx = apintIdx + 1
	Loop
	
End sub
%>

