<!--login_deviceTypeSetter.asp--> 

<%
'************************************************************************
'*  ファイル名　　: login_deviceTypeSetter.asp
'*  機能概要　　　: ログオン時デバイス判断vbscript関数
'*  備考　　　　　: 
'*  更新履歴　　　: Rev 15.6.22 新規作成 by 樋野
'************************************************************************
%>

<%
Sub afSetSessionDeviceType()
'************************************************************************
'*  関数名　　　: Function afSetSessionDeviceType()
'*  機能概要    : デバイス定数をセッションに設定（ユーザエージェントから判定）
'*  引数　　　　: 無し
'*  備考　　　　: 
'*  更新履歴　　: Rev 15.6.22 新規作成 by 樋野
'************************************************************************

    'ﾃﾞﾊﾞｲｽ定数取得
    Session("DeviceNumber") = afGetSessionDeviceType()

    '既存互換用の定数取得
    Session("LogonDevice") = afGetLogonDeviceByDeviceNumber()

End Sub

Function afGetSessionDeviceType()
'************************************************************************
'*  関数名　　　: Function afGetSessionDeviceType()
'*  機能概要    : デバイス定数を取得する（ユーザエージェントから判定）
'*  引数　　　　: 無し
'*  戻り値      : デバイス定数
'*  備考　　　　: 「afSetSessionDeviceType」orログイン画面表示時のみ使用
'*                他は使用禁止 
'*  更新履歴　　: Rev 15.6.22 新規作成 by 樋野
'************************************************************************
Dim xSql
Dim xCnt
Dim xDeviceTbl()
Dim xIdx
Dim xUserAgent
Dim apstrLogName

    afGetSessionDeviceType   = False

    apstrLogName = "afGetSessionDeviceType"	

    xUserAgent = Request.ServerVariables("HTTP_USER_AGENT")

	xSql = ""
	xSql = xSql & "SELECT 文字列"
	xSql = xSql & "      ,定数"
	xSql = xSql & "  FROM MNT_ﾃﾞﾊﾞｲｽ判定  WITH(NOLOCK)"
    xSql = xSql & "  ORDER BY LEN(文字列) DESC"
	'デバイス定数
	Select Case cfMkArraySearchData(xSql, xCnt, xDeviceTbl, False)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "login_deviceTypeSetter.asp:" & Err.Description & "【SQL】" & xSql, "Error","portal")
			Call cfCloseDatabase
			Session("ErrMsg") = "データベースエラー(管理者に問い合わせてください)"
			Response.Redirect "login.asp"
			Exit Function
		Case SQL_DATA_NONE
		Case SQL_SUCCESS
	End Select

    'Session("DeviceNumber")取得
    For xIdx = 0 To xCnt - 1 
        If InStr(1, xUserAgent, xDeviceTbl(0,xIdx)) Then
            afGetSessionDeviceType  =  xDeviceTbl(1,xIdx)
            Exit Function
        End If
    Next   

    'マスタ未登録分
    If  InStr(1, xUserAgent, "Android") Then
        If InStr(1, xUserAgent, "Mobile") Then
            afGetSessionDeviceType = G_CON_DEVICE_ANDROID + G_CON_DEVICE_SMARTPHONE
        Else
            afGetSessionDeviceType = G_CON_DEVICE_ANDROID + G_CON_DEVICE_TABLET
        End If
    Else
        afGetSessionDeviceType = G_CON_DEVICE_PC
    End If

End Function

Function afGetLogonDeviceByDeviceNumber()
'************************************************************************
'*  関数名      : Function afGetLogonDeviceByDeviceNumber()
'*  機能概要    : 既存互換用の定数を取得する
'*  引数        : 無し
'*  戻り値      : デバイス種別
'*  備考        : 「afSetSessionDeviceType」のみ使用(他は使用禁止)
'*              : ここで取得する定数は、food/common/const.aspの定数。
'*  更新履歴    : Rev 15.6.22  新規作成 by 樋野
'*              : Rev 15.10.5  No.15_058 iOS9対応 iPadのデバイス定数が誤っていたので修正 by 吉村
'************************************************************************

    'Session("LogonDevice")用の定数取得
    'iphoneかどうか
    If cfEqDeviceType(G_CON_DEVICE_IPHONE) Then
        afGetLogonDeviceByDeviceNumber = G_CON_IPHONE
        Exit Function
    End If

    'ipadかどうか判定
    If cfEqDeviceType(G_CON_DEVICE_IPAD) Then
        afGetLogonDeviceByDeviceNumber = G_CON_IPAD
        Exit Function
    End If

    'Android携帯かどうか判定
    If cfEqDeviceType(G_CON_DEVICE_ANDROID_PHONE) Then
        afGetLogonDeviceByDeviceNumber = G_CON_ANDROID_PHONE
        Exit Function
    End If

    'Androidﾀﾌﾞﾚｯﾄかどうか判定
    If cfEqDeviceType(G_CON_DEVICE_ANDROID_TABLET) Then
        afGetLogonDeviceByDeviceNumber = G_CON_ANDROID_TABLET
        Exit Function
    End If

    'その他
    afGetLogonDeviceByDeviceNumber = ""

End Function

Function afGetDeviceTypeWithoutOSForError()
'************************************************************************
'*  関数名      : afGetDeviceTypeWithoutOSForError
'*  機能概要    : デバイス種別を取得する（OSは区別しない）
'*  引数        : なし
'*  戻り値      : 以下の値のいずれか
'*              : ・G_CON_DEVICE_PC
'*              : ・G_CON_DEVICE_SMARTPHONE
'*              : ・G_CON_DEVICE_TABLET
'*  備考        : ログイン画面表示時のDB接続前のみ使用(他は使用禁止)
'*  更新履歴　　: Rev 15.6.22 新規作成 by 樋野
'************************************************************************
Dim xUserAgent
Dim xTmp

	xUserAgent = Request.ServerVariables("HTTP_USER_AGENT")
	If InStr(1, xUserAgent, "iPhone") Then
		'iPhone
		xTmp = G_CON_DEVICE_IPHONE
	ElseIf InStr(1, xUserAgent, "iPad") Then
		'iPad
		xTmp = G_CON_DEVICE_IPAD
	Else
		If InStr(1, xUserAgent, "Android") Then
			'Android
			xTmp = G_CON_DEVICE_ANDROID
			If InStr(1, xUserAgent, "Mobile") Then
				xTmp = xTmp + G_CON_DEVICE_SMARTPHONE
			Else
				xTmp = xTmp + G_CON_DEVICE_TABLET
			End If
		Else
			'PC
			xTmp = G_CON_DEVICE_PC
		End If
	End If

	Select Case xTmp
	Case G_CON_DEVICE_IPHONE,G_CON_DEVICE_ANDROID_PHONE
		afGetDeviceTypeWithoutOSForError = G_CON_DEVICE_SMARTPHONE
	Case G_CON_DEVICE_IPAD,G_CON_DEVICE_ANDROID_TABLET
		afGetDeviceTypeWithoutOSForError = G_CON_DEVICE_TABLET
	Case Else
		afGetDeviceTypeWithoutOSForError = G_CON_DEVICE_PC
	End Select
	
End Function

%>