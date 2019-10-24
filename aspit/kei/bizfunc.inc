<%
'HTML表示用にHTMLで表示できない文字列の変換を行う
function ChangeForHTML(sStr)
	dim iIndex
	dim sBuf
	
	sBuf = ""
	if not isnull(sStr) then
		for iIndex = 1 to len(sStr)
			select case mid(sStr,iIndex,1)
				case """"
					sBuf = sBuf & "&quot;" 
				case "<"
					sBuf = sBuf & "&lt;"
				case ">"
					sBuf = sBuf & "&gt;"
				case else
					sBuf = sBuf & mid(sStr,iIndex,1)
			end select
		next
	end if
	ChangeForHTML = sBuf
end function

'HTML表示用に変換した文字列を元に戻す
function ReturnFromHTML(sStr)
	dim iIndex
	dim sBuf
	dim sBuf2
	dim iPos
	
	sBuf = sStr
	
	'&quot;(")の置き換え
	do while instr(sBuf,"&quot;") > 0
		iPos = instr(sBuf,"&quot;")
		sBuf = left(sBuf,iPos -1) & """" & right(sBuf,len(sBuf) - iPos - 5)
	loop
	
	'&lt;(＜)の置き換え
	do while instr(sBuf,"&lt;") > 0
		iPos = instr(sBuf,"&lt;")
		sBuf = left(sBuf,iPos -1) & "<" & right(sBuf,len(sBuf) - iPos - 3)		
	loop
	
	'&gt;(＞)の置き換え
	do while instr(sBuf,"&gt;") > 0
		iPos = instr(sBuf,"&gt;")
		sBuf = left(sBuf,iPos -1) & ">" & right(sBuf,len(sBuf) - iPos - 3)		
	loop
	
	ReturnFromHTML = sBuf
	
end function


'HTML表示用に変換した文字列を元に戻す
'シングルコーテーションが使用されている場合二つに増やす
function ChangeForDB(sStr)
	dim iIndex
	dim sBuf
	dim sBuf2
	dim iPos
	
	'シングルコーテーションの置き換え
	if inStr(sStr,"'") >= 1 then
		sBuf = ""
		for iIndex = 1 to len(sStr)
			if mid(sStr,iIndex,1) = "'" then
				sBuf = sBuf & "''"
			else
				sBuf = sBuf & mid(sStr,iIndex,1)
			end if 
		next
	else
		sBuf = sStr
	end if
	
	'&quot;(")の置き換え
	do while instr(sBuf,"&quot;") > 0
		iPos = instr(sBuf,"&quot;")
		sBuf = left(sBuf,iPos -1) & """" & right(sBuf,len(sBuf) - iPos - 5)
	loop
	
	'&lt;(＜)の置き換え
	do while instr(sBuf,"&lt;") > 0
		iPos = instr(sBuf,"&lt;")
		sBuf = left(sBuf,iPos -1) & "<" & right(sBuf,len(sBuf) - iPos - 3)		
	loop
	
	'&gt;(＞)の置き換え
	do while instr(sBuf,"&gt;") > 0
		iPos = instr(sBuf,"&gt;")
		sBuf = left(sBuf,iPos -1) & ">" & right(sBuf,len(sBuf) - iPos - 3)		
	loop
	
	ChangeForDB = sBuf
	
end function


'先頭から連続する半角英数字の個数を返す
'引数：文字列
'返り値：半角の続く個数
Function CheckURLLen(sStr)
    Dim iIndex
    Dim sCheck
    
    For iIndex = 1 To Len(sStr)
    
        '一文字切り出す
        sCheck = Mid(sStr, iIndex, 1)
        
        '切り出し文字が全角の場合
        If (sCheck = " ") Or (sCheck = "　") Or (Asc(sCheck) < 0) Then
            '全角でなくなった文字の番号を返す
            CheckURLLen = iIndex - 1
            Exit Function
        End If
        
    Next

End Function

'mailto、http、ftp文字列をアンカータグで囲んだ文字列を返す
'引数：文字列
'戻り値：アンカータグを挿入した文字列
Function ChangeUrlToAHref(strSrc)
	dim iNum
	dim iURLLen
	dim sBuf
	dim sCheck
	dim sURL
	dim sDisp
	
	iNum = 0
	do while iNum < len(strSrc)
		sCheck = right(strSrc, len(strSrc) - iNum)
		'アンカータグを作成したい文字列が先頭にきている場合
		if (left(sCheck,5) = "http:") or (left(sCheck,4) = "ftp:") or (left(sCheck,7) = "mailto:") then
			'URLの連続する文字数のチェック、文字列を抽出
			iURLLen = CheckURLLen(sCheck)
			sURL = left(sCheck,iURLLen)
			'mailtoの場合はメールアドレスのみにリンクを張る
			if left(sURL,7) = "mailto:" then
				sDisp = right(sURL,len(sURL) - 7)
			else
				sDisp = sURL
			end if
			'タグの作成
			sBuf = sBuf & "<A Href=""" & sURL & """>" & sDisp & "</A>"
			iNum = iNum + iURLLen
		'先頭に関係のない文字列がきている場合
		else
			sBuf = sBuf & left(sCheck,1)
			iNum = iNum + 1
		end if	
	loop
	
	ChangeUrlToAHref = sBuf
	
end function

'アプリケーションIDを渡すと、URLとアプリケーション名を返す関数
'引数１：アプリケーションID
'引数２：アプリケーション名（値を戻す）
'引数３：URL（値を戻す）
'返り値：成功した場合　１
'　　　　取得できなかった場合　０
Function GetProductInfo(sAppId,strAppName,strURL)
	Dim objCBzXML
	Dim objDic
	Dim i,j
	Dim ProductList()
	dim sMyURL
	dim sSysID
	dim iPos
	
	On Error Resume Next

	'カレントURLを取得
	sMyurl = Request.ServerVariables("URL")
	'カレントURLからシステムIDを取得
	iPos = instr(2,sMyURL,"/")
	sSysID = mid(sMyURL,2,iPos-2)
	
	Set objCBzXML = Server.CreateObject("prjCBzXML.CBzXML")
	
	'仮想ディレクトリ下にある、アプリケーション一覧ファイルをロード
	If objCBzXML.LoadXML(Server.MapPath("/" & sSysID & "/TemplateMgr.XML"),"",false) = 0 Then
		i = 0
		Do
			strVirDir = objCBzXML.GetXValuebyDom("VirDir",CInt(i),"systemID",0)
			sWWWPath = objCBzXML.GetXValuebyDom("VirDir",CInt(i),"systemDir",0)
			If strVirDir = "" Then
				Exit Do
			elseif lcase(strVirDir) = lcase(sSysID) then
				j = 0
				Do
					strAppID = _
						objCBzXML.GetXValuebyDom("VirDir",CInt(i),"app",CInt(j),"appID",0)
					If lcase(strAppID) = lcase(sAppId) then
						sAppName = _
							objCBzXML.GetXValuebyDom("VirDir",CInt(i),"app",CInt(j),"appName",0)
						sAppDir = _
							objCBzXML.GetXValuebyDom("VirDir",CInt(i),"app",CInt(j),"appOutputDir",0)
						If Len(sAppDir) <> Len(sWWWPath) Then
							'アプリケーションのパスから仮想ディレクトリ部分を除く
							sAppDir = Right( sAppDir, Len(sAppDir)-Len(sWWWPath) )
							'URLに変換
							sAppDir = "/" & strVirDir & "/" & Replace(sAppDir, "\" ,"/")
						Else
							sAppDir = "/" & strVirDir
						End If
						strAppName = sAppName
						strURL = sAppDir
						Set objCBzXML = Nothing
						GetProductInfo = 1
						exit function
					elseif strAppID = "" then
						Exit Do
					End If

					j = j + 1
				Loop
			
			End if
			
			i = i + 1
		Loop
	End If

	GetProductInfo = 0

	Set objCBzXML = Nothing

End Function

%>