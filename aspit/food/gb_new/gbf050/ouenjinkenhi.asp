<!-- ouenjinkenhi.asp -->
<%
Function afGetOuenJinkenhi(vKinmuTime,vOuenTime,vTanka,vTankaTime,vKihonKinmuTime, _
							vJinkenhiMarume,vHasuKbn,vJitudoTime,vKihonTanka, _
							ByRef rJinkenhi, ByRef rWorkTime,ByRef rZanGyoTime)
'************************************************************************
'*  関数名　　: afGetOuenJinkenhi()
'*  版数　　　: 001
'*  機能概要　: 応援時間の人件費などを取得
'*  引数　　　: vKinmuTime:出退勤時間
'*  　　　　　: vOuenTime:応援時間(開始終了、休憩)
'*  　　　　　: vTanka:単価金額
'*  　　　　　: vTankaTime:単価時間設定
'*  　　　　　: vKihonKinmuTime:基本勤務時間
'*  　　　　　: vJinkenhiMarume:人件費まるめ区分
'*  　　　　　: vHasuKbn:端数区分
'*  　　　　　: vJitudoTime:実働時間
'*  　　　　　: vKihonTanka:基本単価金額
'*  戻り値　　: True(成功),False(失敗)
'*  備考　　　:
'*  更新履歴　: 2011/09/05 Rev 11.9.5 勤怠応援先人件費対応 by 橋本
'************************************************************************
	Dim	xOuenZangyo
	Dim xOuenJinkenhi
	Dim xOuenWorkTime(4)
	Dim xtmpZangyo
	Dim xOuenZangyoTime(3)
	Dim xTankaTime(3)
	Dim xIdx

	'初期化
	xOuenZangyo        = 0
	xOuenJinkenhi      = 0
	xOuenZangyoTime(0) = 0
	xOuenZangyoTime(1) = 0
	xOuenZangyoTime(2) = 0
	xOuenZangyoTime(3) = 0
	xTankaTime(0) = vTankaTime(0,0)
	xTankaTime(1) = vTankaTime(1,0)
	xTankaTime(2) = vTankaTime(2,0)
	xTankaTime(3) = vTankaTime(3,0)
	
	afGetOuenJinkenhi = False

	'人件費計算
	If cfGetJinkenhi(vKinmuTime, vOuenTime, vTanka, xTankaTime, vKihonKinmuTime, _
		vJinkenhiMarume, vHasuKbn,xOuenJinkenhi, xOuenZangyo, xOuenWorkTime) Then
		Exit Function
	End If

	rJinkenhi    = xOuenJinkenhi
	rWorkTime(1) = xOuenWorkTime(1)
	rWorkTime(2) = xOuenWorkTime(2)
	rWorkTime(3) = xOuenWorkTime(3)
	rWorkTime(4) = xOuenWorkTime(4)
	
	vKinmuTime(1) = vOuenTime(1)

	'労働時間が超過時間を超えた場合(残業計算)
	If xOuenZangyo > 0 Then
		'(単価1～4残業時間)
		'単価時間2が未設定の場合、すべて単価1残業時間
		If vTankaTime(1,0) = "" Then
			xOuenZangyoTime(0) = vJitudoTime - vKihonKinmuTime
		Else
			xOuenZangyoTime(0) = cfGetZangyo(vTankaTime(0,0),vTankaTime(1,0),trim(vOuenTime(2)),trim(vOuenTime(3)), _
											trim(vOuenTime(4)),trim(vOuenTime(5)),trim(vOuenTime(6)),trim(vOuenTime(7)), _
											trim(vKinmuTime(0)),trim(vKinmuTime(1)),vKihonKinmuTime,0,xTankaTime)
			If vTankaTime(2,0) = "" Then
				xOuenZangyoTime(1) = cfGetZangyo(vTankaTime(1,0),vTankaTime(0,0),trim(vOuenTime(2)),trim(vOuenTime(3)), _
												trim(vOuenTime(4)),trim(vOuenTime(5)),trim(vOuenTime(6)),trim(vOuenTime(7)), _
												trim(vKinmuTime(0)),trim(vKinmuTime(1)),vKihonKinmuTime,0,xTankaTime)
			Else
				xOuenZangyoTime(1) = cfGetZangyo(vTankaTime(1,0),vTankaTime(2,0),trim(vOuenTime(2)),trim(vOuenTime(3)), _
												trim(vOuenTime(4)),trim(vOuenTime(5)),trim(vOuenTime(6)),trim(vOuenTime(7)), _
												trim(vKinmuTime(0)),trim(vKinmuTime(1)),vKihonKinmuTime,0,xTankaTime)
				If vTankaTime(3,0) = "" Then
					xOuenZangyoTime(2) = cfGetZangyo(vTankaTime(2,0),vTankaTime(0,0),trim(vOuenTime(2)),trim(vOuenTime(3)), _
													trim(vOuenTime(4)),trim(vOuenTime(5)),trim(vOuenTime(6)),trim(vOuenTime(7)), _
													trim(vKinmuTime(0)),trim(vKinmuTime(1)),vKihonKinmuTime,0,xTankaTime)
				Else
					xOuenZangyoTime(2) = cfGetZangyo(vTankaTime(2,0),vTankaTime(3,0),trim(vOuenTime(2)),trim(vOuenTime(3)), _
													trim(vOuenTime(4)),trim(vOuenTime(5)),trim(vOuenTime(6)),trim(vOuenTime(7)), _
													trim(vKinmuTime(0)),trim(vKinmuTime(1)),vKihonKinmuTime,0,xTankaTime)
					xOuenZangyoTime(3) = cfGetZangyo(vTankaTime(3,0),vTankaTime(0,0),trim(vOuenTime(2)),trim(vOuenTime(3)), _
													trim(vOuenTime(4)),trim(vOuenTime(5)),trim(vOuenTime(6)),trim(vOuenTime(7)), _
													trim(vKinmuTime(0)),trim(vKinmuTime(1)),vKihonKinmuTime,0,xTankaTime)
				End If
			End If
		End If
			
		rZanGyoTime(0) = xOuenZangyoTime(0)
		rZanGyoTime(1) = xOuenZangyoTime(1)
		rZanGyoTime(2) = xOuenZangyoTime(2)
		rZanGyoTime(3) = xOuenZangyoTime(3)
	End If

	afGetOuenJinkenhi = True

End Function

Function afUpDateKintaiJinkenhiF(vJinkenhi,vOuenSelfTenpoJinkenhi,vOuenOtherTenpoJinkenhi,_
								vTankaTime,vOuenSelfTankaTime,vOuenOtherTankaTime, _
								vZanTimes,vOuenSelfTenpoZangyo,vOuenOtherTenpoZangyo, _
								vSinyaTimes,vOuenSelfShinyaTime,vOuenOtherShinyaTime, _
								vSinyaZanTimes,vOuenSelfShinyaZan,vOuenOtherShinyaZan, _
								vKigyoCd,vShainCd,vStrDate)
'************************************************************************
'*  関数名　　: Function afUpDateKintaiJinkenhiF
'*  機能概要　: B_勤怠人件費FのDELETE-INSERT
'*  引数　　　: vJinkenhi				: 勤務自店舗人件費
'*　　　　　　: vOuenSelfTenpoJinkenhi	: 応援自店舗人件費
'*　　　　　　: vOuenOtherTenpoJinkenhi	: 応援他店舗人件費
'*　　　　　　: vTankaTime				: 勤務自店舗単価時間
'*　　　　　　: vOuenSelfTankaTime		: 応援自店舗単価時間
'*　　　　　　: vOuenOtherTankaTime		: 応援他店舗単価時間
'*　　　　　　: vZanTimes				: 勤務自店舗残業単価時間
'*　　　　　　: vOuenSelfTenpoZangyo	: 応援自店舗残業単価時間
'*　　　　　　: vOuenOtherTenpoZangyo	: 応援他店舗残業単価時間
'*　　　　　　: vSinyaTimes				: 勤務自店舗深夜時間
'*　　　　　　: vOuenSelfShinyaTime		: 応援自店舗深夜時間
'*　　　　　　: vOuenOtherShinyaTime	: 応援他店舗深夜時間
'*　　　　　　: vSinyaZanTimes			: 勤務自店舗深夜残業時間
'*　　　　　　: vOuenOtherShinyaZan		: 応援自店舗深夜残業時間
'*　　　　　　: vOuenOtherShinyaZan		: 応援他店舗深夜残業時間
'*　　　　　　: vKigyoCd				: 企業CD
'*　　　　　　: vShainCd				: 社員CD
'*　　　　　　: vStrDate				: 年月日
'*  戻り値　　: True:成功,False	:失敗
'*  備考　　　:
'*  更新履歴　: 2011/09/05 Rev 11.9.5 勤怠応援先人件費対応 by 橋本
'************************************************************************
	Dim xSql
	Dim xRecCount
	
	afUpDateKintaiJinkenhiF = False
	
	xSql = "DELETE FROM B_勤怠人件費F"
	xSql = xSql & " WHERE 企業CD = " & vKigyoCd
	xSql = xSql & " AND 社員CD = " & Trim(vShainCd)
	xSql = xSql & " AND 年月日 = '" & Trim(vStrDate) & "'"
	
	If Not cfExecSql(xSql) Then
		Call csOutputLogTxt(err.number, "afUpDateKintaiJinkenhiF(update.asp):" & err.description & "【SQL】" & xSql, "error", "gbf050")
		Exit Function
	End If
	
	xSql = "INSERT INTO B_勤怠人件費F"
	xSql = xSql & " (企業CD,社員CD,年月日,"
	xSql = xSql & "勤怠自店舗人件費,応援自店舗人件費,応援他店舗人件費,"
	xSql = xSql & "勤怠自店舗単価1時間,応援自店舗単価1時間,応援他店舗単価1時間,"
	xSql = xSql & "勤怠自店舗単価2時間,応援自店舗単価2時間,応援他店舗単価2時間,"
	xSql = xSql & "勤怠自店舗単価3時間,応援自店舗単価3時間,応援他店舗単価3時間,"
	xSql = xSql & "勤怠自店舗単価4時間,応援自店舗単価4時間,応援他店舗単価4時間,"
	xSql = xSql & "勤怠自店舗単価1残業時間,応援自店舗単価1残業時間,応援他店舗単価1残業時間,"
	xSql = xSql & "勤怠自店舗単価2残業時間,応援自店舗単価2残業時間,応援他店舗単価2残業時間,"
	xSql = xSql & "勤怠自店舗単価3残業時間,応援自店舗単価3残業時間,応援他店舗単価3残業時間,"
	xSql = xSql & "勤怠自店舗単価4残業時間,応援自店舗単価4残業時間,応援他店舗単価4残業時間,"
	xSql = xSql & "勤怠自店舗深夜時間,応援自店舗深夜時間,応援他店舗深夜時間,"
	xSql = xSql & "勤怠自店舗深夜残業時間,応援自店舗深夜残業時間,応援他店舗深夜残業時間,ﾕｰｻﾞID,更新日付) VALUES ("
	xSql = xSql & vKigyoCd & "," & Trim(vShainCd) & ",'" & Trim(vStrDate) & "',"
	xSql = xSql & vJinkenhi & "," & vOuenSelfTenpoJinkenhi & "," & vOuenOtherTenpoJinkenhi & ","
	xSql = xSql & Trim(vTankaTime(1)) & "," & Trim(vOuenSelfTankaTime(1)) & "," & Trim(vOuenOtherTankaTime(1)) & ","
	xSql = xSql & Trim(vTankaTime(2)) & "," & Trim(vOuenSelfTankaTime(2)) & "," & Trim(vOuenOtherTankaTime(2)) & ","
	xSql = xSql & Trim(vTankaTime(3)) & "," & Trim(vOuenSelfTankaTime(3)) & "," & Trim(vOuenOtherTankaTime(3)) & ","
	xSql = xSql & Trim(vTankaTime(4)) & "," & Trim(vOuenSelfTankaTime(4)) & "," & Trim(vOuenOtherTankaTime(4)) & ","
	xSql = xSql & Trim(vZanTimes(1)) & "," & Trim(vOuenSelfTenpoZangyo(0)) & "," & Trim(vOuenOtherTenpoZangyo(0)) & ","
	xSql = xSql & Trim(vZanTimes(2)) & "," & Trim(vOuenSelfTenpoZangyo(1)) & "," & Trim(vOuenOtherTenpoZangyo(1)) & ","
	xSql = xSql & Trim(vZanTimes(3)) & "," & Trim(vOuenSelfTenpoZangyo(2)) & "," & Trim(vOuenOtherTenpoZangyo(2)) & ","
	xSql = xSql & Trim(vZanTimes(4)) & "," & Trim(vOuenSelfTenpoZangyo(3)) & "," & Trim(vOuenOtherTenpoZangyo(3)) & ","
	xSql = xSql & Trim(vSinyaTimes) & "," & Trim(vOuenSelfShinyaTime) & "," & Trim(vOuenOtherShinyaTime) & ","
	xSql = xSql & Trim(vSinyaZanTimes) & "," & Trim(vOuenSelfShinyaZan) & "," & Trim(vOuenOtherShinyaZan) & ",'" & Session("LogonID") & "','" & cfSetDatetime & "')"
	
	objConn.execute xSql, xRecCount
	If err<>0 Then
		Call csOutputLogTxt(err.number, "afUpDateKintaiJinkenhiF(ouenjinkenhi.asp):" & err.Description & "【SQL】:" & xSql, "Error", SESSION("PROCID"))
		Exit Function
	End If
	
	afUpDateKintaiJinkenhiF = True
	
End Function
%>