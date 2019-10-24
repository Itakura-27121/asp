<%

' 機能：ログオン
' パラメタ：ユーザID
'			パスワード
' : プロファイル名を返すためのstring変数
' 戻り値：true＝ログオン成功、false＝ログオン失敗
Function Logon( UserID, Password, ProfileName )
	Dim objLogon
	Dim objCertificate
	Dim objEmployee
	Dim objProfile
	Dim objRs
	Dim objRslt
	Dim strError
	Dim bOK
	Dim bExtra
	Dim rsltPass

'	On Error Resume Next

	Session("EmployeeID") = ""
	Session("LastName_Kanji") = ""
	Session("FirstName_Kanji") = ""
	Session("EmailAddress") = ""
	Session("PositionID") = ""	' 役職ID
	Session("GradeID") = ""		' 職掌ID
	Session("OrganizationID") = ""
	Session("Organization") = ""
	Session("ProfileName") = ""
	Session("ErrorID") = ""
	Session("ErrorMsg") = ""

	bOK = False
	bExtra = False

	Set objLogon = Server.CreateObject("BizCommon.Logon")
	If Err.Number <> 0 Then
		Session("ErrorID") = "E08005"
		Set objLogon = Nothing
		Exit Function
	End If

		' レコードセットにユーザIDをセット
		Set objRs = Server.CreateObject("adodb.recordset")
		objRs.Fields.Append "LogonID",200,30
		objRs.Open
		objRs.AddNew "LogonID", UserID
		objRs.Update

		' 権限管理のメソッドを呼び出す
		Set objCertificate = Server.CreateObject("BKIF.Certificate")
		Set objRslt = objCertificate.View(objRs)
		If Err.Number <> 0 Then
			Session("ErrorID") = "E08008"
			Session("ErrorMsg") = Err.Description
			Set objCertificate = Nothing
			Set objRs = Nothing
			Set objRslt = Nothing
			Err.Clear
			Exit Function
		End If

		' 結果セットのパスワードとパラメタのパスワードを比較
		If Not objRslt.EOF Then
			rsltPass = objRslt("Password")
			If IsNull(rsltPass) or IsEmpty(rsltPass) Then
				rsltPass = ""
			End If
			If rsltPass = Password Then
				bOK = True
				bExtra = True
			Else
				Session("ErrorID") = "E08009"
				Session("ErrorMsg") = "パスワードが違います"
			End If
		Else
			Session("ErrorID") = "E08010"
			Session("ErrorMsg") = "ユーザIDが登録されていません"
		End If
'	End If

	If bOK Then
		Session("LogonID") = UserID
		' OKなら社員情報を取得
		If Not GetEmployee( UserID ) Then
			' 失敗しても、とりあえずは無視
		End If
		Logon = True
	Else
		Logon = False
	End If

	Set objRs = Nothing
	Set objCertificate = Nothing
	Set objProfile = Nothing
	Set objRslt = Nothing

End Function

'機能：ログオンIDから、基本情報、組織情報を取得する
'パラメタ：ログオンID
'戻り値：true＝成功、false＝失敗
Function GetEmployee( LogonID )
	Dim objEmployee
	Dim objRs
	Dim objRslt

'	On Error Resume Next
	
	Err.clear
	
	Session("EmployeeID") = ""
	Session("LastName_Kanji") = ""
	Session("FirstName_Kanji") = ""
	Session("EmailAddress") = ""
	Session("PositionID") = ""	' 役職ID
	Session("GradeID") = ""		' 職掌ID
	Session("OrganizationID") = ""
	Session("Organization") = ""

	GetEmployee = False

	Set objRs = Server.CreateObject("adodb.recordset")
	objRs.Fields.Append "LogonID",200,20
	objRs.Open
	objRs.AddNew
	objRs("LogonID") = LogonID
	objRs.Update
	
	'社員の基本情報を取得
	Set objEmployee = Server.CreateObject("BKIF.Employee")
	Set objRslt = objEmployee.Search(objRs)
	If Err.Number <> 0 or objRslt.RecordCount = 0 Then
		Session("ErrorID") = "E08006"
		Session("ErrorMsg") = Err.Description
		Set objEmployee = Nothing
		Set objRs = Nothing
		Set objRslt = Nothing
		Err.Clear
		Exit Function
	End If
	

	objRs.Close
	Set objRs = Nothing
	
	objRslt.MoveFirst
	Session("EmployeeID") = objRslt("EmployeeID")
	Session("LastName_Kanji") = objRslt("LastName_Kanji")
	Session("FirstName_Kanji") = objRslt("FirstName_Kanji")
	Session("EmailAddress") = objRslt("EmailAddress")
'	Session("UserIndex") = objRslt("UserIndex")		' ユーザの種類 (Intra,Extra)
	
	Dim objUser

	Set objUser = Server.CreateObject("BKIF.User")
	If Err.Number <> 0 or objRslt.RecordCount = 0 Then
		Session("ErrorID") = "E08006"
		Session("ErrorMsg") = Err.Description
		Set objUser = Nothing
		Set objRs = Nothing
		Set objRslt = Nothing
		Err.Clear
		Exit Function
	End If
	
	' 今回はIntranet User のみの情報を取得する制限事項
	If Session("UserIndex") = "0" then
		
		Set objRs = Server.CreateObject("adodb.recordset")
		objRs.Fields.Append "EmployeeID",200,20
		objRs.Open
		objRs.AddNew
		objRs("EmployeeID") = Session("EmployeeID")
		objRs.Update

		Set objRslt = objUser.View(objRs)
		
		If Err.Number <> 0 or objRslt.RecordCount = 0 Then
			Session("ErrorID") = "E08006"
			Session("ErrorMsg") = Err.Description
			Set objUser = Nothing
			Set objRs = Nothing
			Set objRslt = Nothing
			Err.Clear
			Exit Function
		End If
		
		objRs.Close
		Set objRs = Nothing
		
		' 兼務対応で組織複数登録されている場合
		' Ver3.0では組織優先度が最優先の場合をとるようにする (兼務対応は今後の課題)
		objRslt.MoveFirst
		Do While Not objRslt.EOF
			If objRslt("Assign_Pri") = 1 then 
				Session("OrganizationID") = objRslt("OrganizationID")
				Session("PositionID") = objRslt("PositionID")
				Session("GradeID") = objRslt("GradeID")
			End If
			objRslt.MoveNext
		Loop

		Set objRs = Server.CreateObject("adodb.recordset")
		objRs.Fields.Append "EmployeeID",200,30
		objRs.Open
		objRs.AddNew
		objRS("EmployeeID") = Session("EmployeeID")
		objRs.Update
		
		Dim objDepartment
		Set objDepartment = Server.CreateObject("BKIF.Department")
		
		Set objRslt = objDepartment.Search(objRs)
		
		If Err.Number <> 0 Then
			Session("ErrorID") = "E08007"
			Session("ErrorMsg") = Err.Description
			Set objEmployee = Nothing
			Set objRs = Nothing
			Set objRslt = Nothing
			Err.Clear
			Exit Function
		End If
		
		objRs.Close
		Set objRs = Nothing
		
		objRslt.MoveFirst
		Do While not objRslt.EOF
			If objRslt("Assign_Pri") = 1 then 
				Session("Organization") = objRslt("Organization")
			End If
			objRslt.MoveNext
		Loop

	End If

	Set objEmployee = Nothing
	Set objDepartment = Nothing
	Set objUser = Nothing
	Set objRs = Nothing
	Set objRslt = Nothing

	GetEmployee = True

End Function

'機能：社員IDとプロダクト名から、プロファイル名を取得する
'パラメタ：社員ID、プロダクト名
'戻り値：true＝成功、false＝失敗
Function GetProfileName( EmployeeID, ProductName )
	Dim objProfile
	Dim objRs
	Dim objRslt
	Dim objRslt2

	'On Error Resume Next

	GetProfileName = False

	Set objRs = Server.CreateObject("adodb.recordset")
	ProductName = "アクセス権テスト"
	objRs.Fields.Append "EmployeeID",200,30
	objRs.Fields.Append "ProductName",200,50
	objRs.Open
	objRs.AddNew "EmployeeID", EmployeeID
	objRs.Update "ProductName", ProductName
	
	'権限管理からプロファイル名を取得
	Set objProfile = Server.CreateObject("BKIF.Profile")
	Set objRslt2 = objProfile.View(objRs)
	If Err.Number <> 0 Then
		Session("ErrorID") = "E08011"
		Session("ErrorMsg") = Err.Description
		Set objCertificate = Nothing
		Set objProfile = Nothing
		Set objRs = Nothing
		Set objRslt = Nothing
		Err.Clear
		Exit Function
	End If

	If Not objRslt2.EOF Then
		Session("ProfileName") = objRslt2("FileName")
	Else
		Session("ProfileName") = ""
	End If

	Set objProfile = Nothing
	Set objRs = Nothing
	Set objRslt = Nothing

	GetProfileName = True

End Function


' 機能：ログオンしているかどうかのチェック
' パラメタ：ユーザID
' 戻り値：true＝ログオン済み、false＝ログオンしていない
Function LogonChk( UserID )

'	On Error Resume Next

	If Session("UserID") = UserID Then
		LogonChk = True
	Else
		LogonChk = False
	End If
End Function

' 機能：パラメタのプロダクトのスタートURLを返す
' パラメタ：プロダクト名
' 戻り値：スタートURL文字列
Function GetStartURL( ProductName )
	Dim objProduct
	Dim objRs
	Dim objRslt

'	On Error Resume Next

	' レコードセットにプロダクト名をセット
	Set objRs = Server.CreateObject("adodb.recordset")
	objRs.Open
	objRs.AddNew
	objRs("ProductName ") = ProductName
	objRs.Update
	If Err.Number <> 0 Then
		Session("ErrorID") = "E00002"
		Session("ErrorMsg") = Err.Description
		Exit Function
	End If

	' 権限管理のメソッドを呼び出す
	Set objProduct = Server.CreateObject("BKIF.Product")
	Set objRslt = objProduct.View(objRs)
	If Err.Number <> 0 Then
		Session("ErrorID") = "E00002"
		Session("ErrorMsg") = Err.Description
		Err.Clear
		Exit Function
	End If

	GetStartURL = objRslt("URL")

	Set objProduct = Nothing
	Set objRs = Nothing
	Set objRslt = Nothing

End Function

'機能：ログオフ
Sub Logoff()
	Session.Abandon
End Sub

'機能：パスワードを変更する
'パラメタ：ユーザID、旧パスワード、新パスワード
Sub ChangePassword(UserID, OldPassword, NewPassword)
	Dim objRs1
	Dim objRs2
	Dim objRslt
	Dim objCertificate

'	On Error Resume Next

	' ひとつめのレコードセットにユーザID、旧パスワードをセット
	Set objRs1 = Server.CreateObject("adodb.recordset")
	objRs1.Fields.Append "LogonID",200,30
	objRs1.Fields.Append "Password",200,20
	objRs1.Open
	objRs1.AddNew "LogonID",UserID
	objRs1.Update "Password",OldPassword

	'ふたつめのレコードセットに新パスワードをセット
	Set objRs2 = Server.CreateObject("adodb.recordset")
	objRs2.Fields.Append "Password",200,20
	objRs2.Open
	objRs2.AddNew "Password",NewPassword
	objRs2.Update

	' 権限管理のメソッドを呼び出す
	Set objCertificate = Server.CreateObject("BKIF.Certificate")
	Set objRslt = objCertificate.Change(objRs1,objRs2)
	If Err.Number <> 0 Then
		Session("ErrorID") = "E08015"
		Session("ErrorMsg") = Err.Description
		Set objCertificate = Nothing
		Set objRs1 = Nothing
		Set objRs2 = Nothing
		Set objRslt = Nothing
		Err.Clear
		Exit Sub
	End If

	Set objRs1 = Nothing
	Set objRs2 = Nothing
	Set objRslt = Nothing
	Set objCertificate = Nothing

End Sub

'機能：登録しているサービスを取得する
'パラメタ：プロダクト名
'戻り値：サービスIDとサービス名を格納した配列
Function GetAllServices(ProductName)
	Dim objService
	Dim objRs
	Dim objRslt
	Dim i
	Dim AllServices()

'	On Error Resume Next

	Set objRs = Server.CreateObject("adodb.recordset")
	objRs.Fields.Append "ProductName",200,50
	objRs.Open
	objRs.AddNew "ProductName", ProductName
	objRs.Update

	'登録されているサービスを取得
	Set objService = Server.CreateObject("BKIF.Service")
	Set objRslt = objService.Search(objRs)

	If Err.Number <> 0 Then
		Session("ErrorID") = "E00011"
		Session("ErrorMsg") = Err.Description
		Set objService = Nothing
		Set objRs = Nothing
		Set objRslt = Nothing
		Exit Function
	End If

	If objRslt.RecordCount > 0 Then
		Redim AllServices(1, objRslt.RecordCount-1)
	Else
		Redim AllServices(1, 0)
	End If
	i = 0
	Do While Not objRslt.EOF
		AllServices(0,i) = objRslt("ServiceName")
		AllServices(1,i) = objRslt("ServiceID")
		i = i + 1
		objRslt.MoveNext
	Loop

	Set objService = Nothing
	Set objRs = Nothing
	objRslt.Close
	Set objRslt = Nothing

	GetAllServices = AllServices

End Function

'機能：プロダクト名とサービス名からサービスIDを取得する
'パラメタ：プロダクト名、サービス名
'戻り値：サービスID
Function GetServiceIDByName(ProductName, ServiceName)
	Dim services
	Dim j

'	On Error Resume Next

	GetServiceIDByName = ""

	'プロダクト内の全サービスを取得
	services = GetAllServices(ProductName)
	'サービス名が一致するものを探す
	For j = 0 To UBound(services,2)
		If services(0,j) = ServiceName Then
			GetServiceIDByName = services(1,j)
			Exit For
		End If
	Next

End Function

'機能：サービスを登録する
'パラメタ：プロダクト名、組織ID、サービス名
'戻り値：サービスID
Function InsertService(ProductName, OrganizationID, ServiceName)
	Dim objService
	Dim objRs
	Dim objRslt

'	On Error Resume Next

	If OrganizationID = "" Then
		'組織IDがない場合は、最上位の組織IDで登録する
		OrganizationID = GetTopOrganizationID
	End If

	If OrganizationID = "" Then
		'組織IDが取得できない場合はサービス登録できない
		Session("ErrorID") = "E00014"
		InsertService = False
		Exit Function
	Else
		Set objRs = Server.CreateObject("adodb.recordset")
		objRs.Fields.Append "ServiceName",200,50
		objRs.Fields.Append "OrganizationID",200,30
		objRs.Fields.Append "ProductName",200,50
		objRs.Open
		objRs.AddNew "ServiceName", ServiceName
		objRs.Update "OrganizationID", OrganizationID
		objRs.Update "ProductName", ProductName

		Set objService = Server.CreateObject("BKIF.Service")
		Set objRslt = objService.Insert(objRs)

		Set objService = Nothing
		Set objRs = Nothing

		If Err.Number <> 0 Then
			Session("ErrorID") = "E00012"
			Session("ErrorMsg") = Err.Description
			InsertService = False
			Exit Function
		End If
	End If

	InsertService = objRslt("ServiceID")
	Set objRslt = Nothing

End Function

'機能：最上位の組織IDを取得する
'パラメタ：なし
'戻り値：最上位の組織ID
Function GetTopOrganizationID
	Dim objDepartment
	Dim objRslt

'	On Error Resume Next

	Set objDepartment = Server.CreateObject("BKIF.Department")
	Set objRslt = objDepartment.Tview

	Set objDepartment = Nothing
	If Err.Number <> 0 Then
		Session("ErrorID") = "E00013"
		Session("ErrorMsg") = Err.Description
		Set objRslt = Nothing
		Exit Function
	End If

	If Not objRslt.EOF Then
		GetTopOrganizationID = objRslt("OrganizationID")
	End If

	objRslt.Close
	Set objRslt = Nothing

End Function

'機能：サービスのアクセス権を設定する
'パラメタ：サービスID、
'          権限情報区分（0=全社 1=組織（2=未使用）3=プロジェクト 4=個人）、
'          権限対象区分ID（1=組織ID 3=プロジェクトID 4=社員ID）（オプション）、
'          権限付与対象区分（a=全員 b=役職付帯 c=職掌付帯）（オプション）、
'          権限付与対象上限（オプション）、
'          権限付与対象下限（オプション）、
'          権限レベル（1=Read 2=Write 3=1+2 4=Execute 5=1+4 6=2+4 7=3+4 8=Delete 9=1+8
'           10=2+8 11=3+8  12=4+8  13=5+8  14=6+8 15=7+8）（オプション）
'戻り値：成功=true、失敗=false
Function InsertAccessRight(ServiceID,InfoDivision,ObjectID,Target,Upper,Lower,PowerLevel)
	Dim objAccessRight
	Dim objRs
	Dim objRslt

'	On Error Resume Next

	Set objRs = Server.CreateObject("adodb.recordset")
	objRs.Fields.Append "ServiceID",200,50
	objRs.Fields.Append "InfoDivision",200,1
	objRs.Fields.Append "ObjectID",200,30
	objRs.Fields.Append "Target",200,1
	objRs.Fields.Append "Upper",3,4
	objRs.Fields.Append "Lower",3,4
	objRs.Fields.Append "PowerLevel",3,4

	objRs.Open
	objRs.AddNew "ServiceID", ServiceID
	objRs.Update "InfoDivision", InfoDivision
	objRs.Update "ObjectID", ObjectID
	objRs.Update "Target", Target
	If Upper <> "" Then
		objRs.Update "Upper", Upper
	Else
		objRs.Update "Upper", 0
	End If
	If Lower <> "" Then
		objRs.Update "Lower", Lower
	Else
		objRs.Update "Lower", 0
	End If
	objRs.Update "PowerLevel", PowerLevel

	Set objAccessRight = Server.CreateObject("BKIF.AccessRight")
	Set objRslt = objAccessRight.Insert(objRs)

	Set objAccessRight = Nothing
	Set objRs = Nothing
	Set objRslt = Nothing

	If Err.Number <> 0 Then
		Session("ErrorID") = "E00015"
		Session("ErrorMsg") = Err.Description
		InsertAccessRight = False
		Exit Function
	End If

	InsertAccessRight = True

End Function

'機能：指定した社員IDとサービスIDから、設定されている権限レベルを取得する
'パラメタ：社員ID、サービスID
'戻り値：権限レベル
Function GetAccessRightByEmployeeID(EmployeeID,ServiceID)
	Dim objAccessRight
	Dim objRs
	Dim objRslt

'	On Error Resume Next

	Set objRs = Server.CreateObject("adodb.recordset")
	objRs.Fields.Append "EmployeeID",200,30
	objRs.Fields.Append "ServiceID",200,20
	objRs.Open
	objRs.AddNew "EmployeeID", EmployeeID
	objRs.Update "ServiceID", ServiceID

	Set objAccessRight = Server.CreateObject("BKIF.AccessRight")
	Set objRslt = objAccessRight.Search(objRs)

	Set objAccessRight = Nothing
	Set objRs = Nothing

	If Err.Number <> 0 Then
		Session("ErrorID") = "E00016"
		Session("ErrorMsg") = Err.Description
		Set objRslt = Nothing
		Exit Function
	End If

	If Not objRslt.EOF Then
		GetAccessRightByEmployeeID = objRslt("PowerLevel")
	Else
		GetAccessRightByEmployeeID = 0
	End If

	Set objRslt = Nothing

End Function

'機能：プロダクトを登録する
'パラメタ：プロダクト名
'戻り値：なし
Function InsertProduct(ProductName)
	Dim objProduct
	Dim objRs
	Dim objRslt

'	On Error Resume Next

    Set objProduct = Server.CreateObject("BKIF.Product")
	Set objRs = Server.CreateObject("adodb.recordset")
    objRs.Fields.Append "ProductName", adVarChar, 50
    objRs.Open
    objRs.AddNew "ProductName", ProductName

    Set objRslt = objProduct.View(objRs)
    'なければ追加
    If objRslt.EOF Then
        Set objRslt = objProduct.Insert(objRs)
    End If

	Set objProduct = Nothing
	Set objRs = Nothing
	Set objRslt = Nothing

	If Err.Number <> 0 Then
		Session("ErrorID") = "E00017"
		Session("ErrorMsg") = Err.Description
		Set objRslt = Nothing
		Exit Function
	End If

End Function

'機能：指定されたアプリケーションに対する社員IDの権限レベルが4が含まれているかどうかを返す
'パラメタ：社員ID、アプリケーション表示名
'戻り値：権限レベルが0か4=true、そうでなければfalse
Function CheckAppAccess(EmployeeID, AppName)

	Dim serviceID, iLevel
	serviceID = ""
	iLevel = 0
	serviceID = GetServiceIDByName(AppName, "ServiceAccessRight")
	' サービス名をServiceAccessRightにする

	If Session("ErrorID") <> "" Then
		CheckAppAccess = False
		Exit Function
	End If

	If trim(serviceID) = "" Then
		CheckAppAccess = True
	Else
		iLevel = GetAccessRightByEmployeeID(EmployeeID, serviceID) 

		If Session("ErrorID") <> "" Then
			Exit Function
		End If

		If CInt(iLevel) = 4 Or CInt(iLevel) = 5 Or CInt(iLevel) = 6 Or _
		   CInt(iLevel) = 7 Or CInt(iLevel) = 12 Then
			CheckAppAccess = True
		Else
			CheckAppAccess = False
			Session("ErrorID") = "E00010"
			Session("ErrorMsg") = "アクセス権が許可されてません"
		End If
	End If

End Function

%>
