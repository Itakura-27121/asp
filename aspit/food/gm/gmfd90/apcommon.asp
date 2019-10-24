<%
'************************************************************************
'*  ファイル名      : apcommon.asp
'*  版数            : 001
'*  機能概要        : GMFD90用共用vbScript関数ASP
'*  備考            :
'*  更新履歴        : 2006/09/08 Ver 6.9.8 新規作成  by T.Yoshimura
'************************************************************************
Const GMFD90_DEBUG = False	'デバッグ機能有効フラグ
Const USE_TIMER = False	'性能調査有効フラグ

Function afIsDebug()
'************************************************************************
'*  関数名      : afIsDebug()
'*  機能概要    : デバッグ判定用関数（定数名はソースに見せない）
'*  戻り値      : True:デバッグ有効、False:デバッグ無効
'************************************************************************
	If GMFD90_DEBUG Then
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
	If GMFD90_DEBUG Then
		afNotDebug = False
	Else
		afNotDebug = True
	End If
End Function

Function afGetMessage(apintMsgCd)
'************************************************************************
'*  関数名      : afGetMessage()
'*  版数        : 001
'*  機能概要    : asDisplayMsg用のメッセージを返却する
'*  引数        : apintMsgCd:メッセージCD
'*  戻り値      : asDisplayMsg用のメッセージ
'*  備考        :
'*  更新履歴    : 2006/09/08 Ver 6.9.8 新規作成  by T.Yoshimura
'************************************************************************
	Select Case apintMsgCd
	Case 4
		afGetMessage = "登録が完了しました"
	Case 5
		afGetMessage = "更新が完了しました"
	Case 99
		afGetMessage = "不正データです。"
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
	If GMFD90_DEBUG Then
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
	If GMFD90_DEBUG Then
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
%>

