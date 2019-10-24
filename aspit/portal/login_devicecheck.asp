<!--login_devicecheck.asp-->
<%
'************************************************************************
'*  ファイル名　　: login_devicecheck.asp
'*  機能概要　　　: ログオン時デバイス判断vbscript関数
'*  備考　　　　　: 使用する際は、common_t/include.aspをインクルードすること
'*  更新履歴　　　: Rev 11.12.7 新規作成 by 神田
'************************************************************************
%>

<%
Function afCheckLogonDevice(byRef rErrMsg , byVal vDBFlg)
'************************************************************************
'*  関数名　　: Function afCheckLogonDevice()
'*  機能概要　: 使用デバイス判断
'*  引数　　　: rErrMsg : 使用不可時のメッセージ(返り値)
'*  　　　　　: vDBFlg  : DB接続[True/False]
'*  戻り値　　: SQL_SUCCESS   : 使用可
'*  　　　　　: SQL_DATA_NONE : 使用不可
'*  　　　　　: SQL_NG        : エラー
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.7 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xValue
Dim xTanmatuKubun	'端末区分[0:PC 1:iOS 2:Android]
Dim xUserAgent		'ﾕｰｻﾞｰｴｰｼﾞｪﾝﾄ

	'メッセージの初期化
	rErrMsg = ""

	'①各値をセット
	'  端末区分
	xTanmatuKubun = afGetLogonDeviceType()
	'  ﾕｰｻﾞｰｴｰｼﾞｪﾝﾄを取得
	xUserAgent = Request.ServerVariables("HTTP_USER_AGENT")

	'②ﾃﾞﾊﾞｲｽ判断ﾁｪｯｸが必要かどうか
	xSql = ""
	xSql = xSql & "SELECT TOP(1)*"
	xSql = xSql & "  FROM M_Aspit使用可能端末OS"
	xSql = xSql & " WHERE 端末区分 = " & xTanmatuKubun
	Select Case cfGetSearchData(xSql,xValue,vDBFlg)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afCheckLogonDevice(login_devicecheck.asp):" & Err.Description & "【SQL】" & xSql, "Error","portal")
			afCheckLogonDevice = SQL_NG
			Exit Function

		Case SQL_DATA_NONE
		'取得ﾃﾞｰﾀなし
			'ﾃﾞﾊﾞｲｽ判断ﾁｪｯｸ無し(使用可能)
			afCheckLogonDevice = SQL_SUCCESS
			Exit Function

		Case SQL_SUCCESS
		'取得ﾃﾞｰﾀ有り
			'ﾃﾞﾊﾞｲｽ判断ﾁｪｯｸ必要！

			'③ﾃﾞﾊﾞｲｽ判断ﾁｪｯｸ
			'  ﾕｰｻﾞｰｴｰｼﾞｪﾝﾄにOS判断文字列が該当するﾃﾞｰﾀが存在するかどうか
			xSql = ""
			xSql = xSql & "SELECT TOP(1)*"
			xSql = xSql & "  FROM M_Aspit使用可能端末OS"
			xSql = xSql & " WHERE 端末区分 = " & xTanmatuKubun
			xSql = xSql & "   AND CHARINDEX(OS判断文字列,'" & xUserAgent & "') > 0"
			Select Case cfGetSearchData(xSql,xValue,vDBFlg)
				Case SQL_NG
				'ｴﾗｰ
					Call csOutputLogTxt(Err.Number, "afCheckLogonDevice(login_devicecheck.asp):" & Err.Description & "【SQL】" & xSql, "Error","portal")
					afCheckLogonDevice = SQL_NG
					Exit Function

				Case SQL_DATA_NONE
				'取得ﾃﾞｰﾀなし
					'使用不可
					rErrMsg = afGetDeviceErrorMessage(xTanmatuKubun)
					afCheckLogonDevice = SQL_DATA_NONE
					Exit Function

				Case SQL_SUCCESS
				'取得ﾃﾞｰﾀ有り
					'使用可能
					afCheckLogonDevice = SQL_SUCCESS
					Exit Function
			End Select

	End Select


End Function
%>

<%
Function afGetDeviceErrorMessage(vDeviceType)
'************************************************************************
'*  関数名　　: Function afGetDeviceErrorMessage()
'*  機能概要　: 使用不可時のメッセージ取得
'*  引数　　　: vDeviceType : デバイス種類[0:PC 1:iOS 2:Android]
'*  戻り値　　: 表示メッセージ
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.7 新規作成 by 神田
'************************************************************************
Dim xMessage

	xMessage = ""
	Select Case CStr(vDeviceType)
		Case "0"
		'PCの場合
			xMessage = "当ページは、ご利用のブラウザではご利用できません。"
		
		Case Else
		'iOS,Androidの場合
			xMessage = xMessage & "当ページは、"
			xMessage = xMessage & "<br>"
			xMessage = xMessage & "ご利用のOSバージョンでは"
			xMessage = xMessage & "<br>"
			xMessage = xMessage & "ご利用できません。"
			xMessage = xMessage & "<br>"
			xMessage = xMessage & "現在対応しているOSの"
			xMessage = xMessage & "<br>"
			xMessage = xMessage & "バージョンは以下になります。"

	End Select
	
	afGetDeviceErrorMessage = xMessage

End Function
%>

<%
Function afGetActiveDeviceData(byVal vDeviceType , byRef rCount , byRef rArray() , byVal vDbFlg)
'************************************************************************
'*  関数名　　: Function afGetActiveDeviceData()
'*  機能概要　: 使用可能デバイス一覧データを取得
'*  引数　　　: vDeviceType : デバイス種類[0:PC 1:iOS 2:Android]
'*  　　　　　: rCount      : データ件数
'*  　　　　　: rArray      : 検索結果データ(返り値)
'*  　　　　　: vDbFlg      : DB接続[True/False]
'*  戻り値　　: True:成功 / False:失敗
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.7 新規作成 by 神田
'************************************************************************
Dim xSql

	afGetActiveDeviceData = False

	'PCの場合は一覧データは非表示
	If CStr(vDeviceType) = "0" Then
		afGetActiveDeviceData = True
		Exit Function
	End If

	xSql = ""
	xSql = xSql & "SELECT OS判断文字列"
	xSql = xSql & "  FROM M_Aspit使用可能端末OS"
	xSql = xSql & " WHERE 端末区分 = " & vDeviceType
	xSql = xSql & " ORDER BY OS判断文字列"
	Select Case cfMkArraySearchData(xSql, rCount, rArray, vDbFlg)
		Case SQL_NG
		'ｴﾗｰ
			Call csOutputLogTxt(Err.Number, "afGetActiveDeviceData(login_devicecheck.asp):" & Err.Description & "【SQL】" & xSql, "Error","portal")
			Exit Function

		Case SQL_DATA_NONE
		'取得ﾃﾞｰﾀなし

		Case SQL_SUCCESS
		'取得ﾃﾞｰﾀ有り
	
	End Select

	afGetActiveDeviceData = True

End Function
%>

<%
Function afGetLogonDeviceType()
'************************************************************************
'*  関数名　　: Function afGetLogonDeviceType()
'*  機能概要　: ログオン端末区分を取得
'*  引数　　　: 無し
'*  戻り値　　: 端末区分[0:PC 1:iOS 2:Android]
'*  備考　　　: 
'*  更新履歴　: Rev 11.12.7 新規作成 by 神田
'************************************************************************

	If cfEqDeviceType(G_CON_DEVICE_PC) Then
	'*****PC*****
		afGetLogonDeviceType = 0
	End If
	If cfEqDeviceType(G_CON_DEVICE_IOS) Then
	'*****iOS*****
		afGetLogonDeviceType = 1
	End If
	If cfEqDeviceType(G_CON_DEVICE_ANDROID) Then
	'*****Android*****
		afGetLogonDeviceType = 2
	End If

End Function
%>