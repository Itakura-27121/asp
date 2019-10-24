<SCRIPT LANGUAGE="VBScript" RUNAT="Server">

Sub Bizaction_AppSetting

   On Error Resume Next

   Dim intConnIdx

   Dim BIZSERVER2_aspitdb_ConnStr
   Dim BIZSERVER2_aspitdb_sa_ConnStr
   Dim BIZSERVER2_aspitdb_Conn()
   Dim BIZSERVER2_aspitdb_sa_Conn()
   Dim BIZSERVER2_aspitdb_Conn_flg()
   Dim BIZSERVER2_aspitdb_sa_Conn_flg()

   BIZSERVER2_aspitdb_ConnStr = "Provider=sqloledb;Server=BIZSERVER2;Database=aspitdb;UID=sa;PWD="
   BIZSERVER2_aspitdb_sa_ConnStr = "Provider=sqloledb;Server=BIZSERVER2;Database=aspitdb;UID=sa;PWD="
   ReDim BIZSERVER2_aspitdb_Conn(9)
   ReDim BIZSERVER2_aspitdb_sa_Conn(9)
   ReDim BIZSERVER2_aspitdb_Conn_flg(9)
   ReDim BIZSERVER2_aspitdb_sa_Conn_flg(9)
   For intConnIdx = LBound(BIZSERVER2_aspitdb_Conn) To UBound(BIZSERVER2_aspitdb_Conn)
      Set BIZSERVER2_aspitdb_Conn(intConnIdx) = Server.CreateObject("adodb.connection")
      If IsObject(BIZSERVER2_aspitdb_Conn(intConnIdx)) = False Then
         Application("ErrorID") = "E00001"
         Exit For
      End If
      BIZSERVER2_aspitdb_Conn(intConnIdx).Open BIZSERVER2_aspitdb_ConnStr
      If Err.Number <> 0 Then
         Application("ErrorID") = "E00002"
         Application("ErrorMsg") = Err.Description
      End If
   Next

   For intConnIdx = LBound(BIZSERVER2_aspitdb_sa_Conn) To UBound(BIZSERVER2_aspitdb_sa_Conn)
      Set BIZSERVER2_aspitdb_sa_Conn(intConnIdx) = Server.CreateObject("adodb.connection")
      If IsObject(BIZSERVER2_aspitdb_sa_Conn(intConnIdx)) = False Then
         Application("ErrorID") = "E00001"
         Exit For
      End If
      BIZSERVER2_aspitdb_sa_Conn(intConnIdx).Open BIZSERVER2_aspitdb_sa_ConnStr
      If Err.Number <> 0 Then
         Application("ErrorID") = "E00002"
         Application("ErrorMsg") = Err.Description
      End If
   Next

   Application("BIZSERVER2_aspitdb_Conn") = BIZSERVER2_aspitdb_Conn
   Application("BIZSERVER2_aspitdb_sa_Conn") = BIZSERVER2_aspitdb_sa_Conn
   Application("BIZSERVER2_aspitdb_Conn_flg") = BIZSERVER2_aspitdb_Conn_flg
   Application("BIZSERVER2_aspitdb_sa_Conn_flg") = BIZSERVER2_aspitdb_sa_Conn_flg
   Application("BIZSERVER2_aspitdb_ConnStr") = BIZSERVER2_aspitdb_ConnStr
   Application("BIZSERVER2_aspitdb_sa_ConnStr") = BIZSERVER2_aspitdb_sa_ConnStr


   Dim iRslt
   Dim objCBzXML

   Set objCBzXML = Server.CreateObject("prjCBzXML.CBzXML")
   If IsObject(objCBzXML) = False Then
      Application("ErrorID") = "E00003"
   Else
      iRslt = objCBzXML.LoadXML(Server.MapPath("/pwd/GLOBALpwd.XML"),,False)
      If iRslt <> 0 Then
         Application("ErrorID") = "E00004"
         Application("ErrorMsg") = "ファイル名：" & Server.MapPath("/pwd/GLOBALpwd.XML")
      Else
         Set Application("objCBzXML") = objCBzXML
      End If
   End If
   Application("strErrFileName") = "D:\katayama\BizErrors.ini"

   Dim objFS
   Dim strLogFileName

   Set objFS = Server.CreateObject("Scripting.FileSystemObject")
   If not objFS.FolderExists(Server.MapPath("./") & "\Log") then
      objFS.CreateFolder(Server.MapPath("./") & "\Log")
   End If
   strLogFileName = Server.MapPath("./") & "\Log\pwd-" & Year(now) & Month(now) & Day(now) & Hour(now) & Minute(now) & Second(now) & ".log"
   Dim objpwdFile
   Set objpwdFile = objFS.CreateTextFile(strLogFileName)
   objpwdFile.Close
   Set objpwdFile = Nothing
   Application("pwd-LogFile") = strLogFileName

End Sub

Sub Bizaction_InUseConnSetting

   Set Session("InuseConnIdx") = Server.CreateObject("Scripting.Dictionary")

End Sub

Sub Bizaction_InUseConnReset
   Dim keys
   Dim items
   Dim flgs
   Dim i

   keys = Session("InuseConnIdx").Keys
   items = Session("InuseConnIdx").Items
   For i = 0 To Session("InuseConnIdx").Count - 1
       flgs = Application(items(i))
       flgs(keys(i)) = False
       Application(items(i)) = flgs
   Next

End Sub

Sub Bizaction_AppReset

   Set Application("BIZSERVER2_aspitdb_Conn") = Nothing
   Set Application("BIZSERVER2_aspitdb_sa_Conn") = Nothing
   Set Application("BIZSERVER2_aspitdb_Conn_flg") = Nothing
   Set Application("BIZSERVER2_aspitdb_sa_Conn_flg") = Nothing
   Set Application("BIZSERVER2_aspitdb_ConnStr") = Nothing
   Set Application("BIZSERVER2_aspitdb_sa_ConnStr") = Nothing
   Set Application("objCBzXML") = Nothing
   Set Application("strErrFileName") = Nothing

End Sub

</SCRIPT>
