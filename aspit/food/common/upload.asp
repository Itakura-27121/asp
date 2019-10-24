<%@ Language=VBScript %>
<% Option Explicit %>
<% Response.Buffer = True 
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="include.asp"-->
<!-- Revision 14.2.12 upload -->

<%
'************************************************************************
'*  ファイル名　  : upload.asp
'*  版数　　　　　: 001
'*  機能概要　　　: ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ(ﾕﾆｼｽCOM使用版)
'*  備考　　　　　: IISの設定によりServer.MapPath(LOAD_MAPPATH)の
'*  　　　　　　　: カッコ内の文字列を変更の必要あり
'*  更新履歴　　　: 2001/06/28 Ver 001 版数を001とする  by 志藤
'*  更新履歴　　　: 2002/08/26 Rev 1.5.2 ﾃｰﾌﾞﾙに有る企業だけGAP070を起動する
'*  更新履歴　　　: 2002/09/11 Rev 1.6.2 店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞ対応  by 宮城
'*  更新履歴　　　: 2003/06/17 Rev 1.7.2 売上ｱｯﾌﾟﾛｰﾄﾞ対応  by 藤田
'*  更新履歴　　　: 2003/09/25 Rev 3.9.25 勤怠予定ｱｯﾌﾟﾛｰﾄﾞ対応  by 山村
'*  更新履歴　　　: 2004/02/09 Rev 4.2.10 ﾈｯﾄﾜｰｸﾄﾞﾗｲﾌﾞを使用しないように変更  by 山村
'*  更新履歴　　　: 2004/06/15 Rev 4.6.15 予算ｱｯﾌﾟﾛｰﾄﾞの引数にユーザID追加  by 山村
'*  更新履歴　　　: 2004/08/05 Rev 4.8.5 店舗ﾒﾆｭｰｱｯﾌﾟﾛｰﾄﾞの引数にﾛｸﾞｲﾝﾕｰｻﾞID追加  by toho大森
'*  更新履歴　　　: 2004/09/16 Rev 4.9.16 OBｱｯﾌﾟﾛｰﾄﾞの引数にユーザID追加  by 山村
'*  更新履歴　　　: 2005/01/17 Rev 5.1.17 ﾚｼﾋﾟﾏｽﾀｱｯﾌﾟﾛｰﾄﾞ対応  by 元野
'*  更新履歴　　　: 2005/04/18 Rev 5.4.18 従業員ｱｯﾌﾟﾛｰﾄﾞ対応  by 元野
'*  更新履歴　　　: 2005/09/26 Rev 5.9.26 発注ﾃﾞｰﾀｱｯﾌﾟﾛｰﾄﾞ対応  by toho大森
'*  更新履歴　　　: 2005/11/01 Rev 5.11.1 店舗メニュー部門アップロード対応 by 安倍
'*  更新履歴　　　: 2005/11/01 Rev 5.11.1 棚卸ｱｯﾌﾟﾛｰﾄﾞ対応 by 山村
'*  更新履歴　　　: 2006/06/13 Rev 6.6.13 ﾛｸﾞ出力対応 by 山村
'*  更新履歴　　　: 2006/08/25 Rev 6.8.25 ﾒﾆｭｰﾏｽﾀｱｯﾌﾟﾛｰﾄﾞ対応 by 安倍
'*  更新履歴　　　: 2008/06/09 Rev 8.6.9　売上取込の引数変更（税込/税抜切替用） by 大庭
'*  更新履歴　　　: 2009/06/03 Rev 9.6.3  ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ方法の変更 by 北原
'*  更新履歴　　　: 2009/06/29 Rev 9.6.29 在庫ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ追加 by M.Iiduka
'*  更新履歴　　　: 2009/07/29 Rev 9.7.29 BASPを使用したupload処理関数を追加 by 鈴木
'*  更新履歴　　　: 2010/01/14 Rev 10.1.14 [店舗ﾒﾆｭｰ/店舗ﾒﾆｭｰ部門ｱｯﾌﾟﾛｰﾄﾞ]正常終了時のﾒｯｾｰｼﾞ変更 by M.Iiduka
'*                                         未検証のものはBASPを使用しないよう変更
'*                                         ※現状BASP:"zaiko","tenpomenu","tenpomenubumon","jugyoin"
'*  更新履歴　　　: Rev 12.1.23 管理者ログオンでのｵｰﾀﾞｰﾌﾞｯｸｱｯﾌﾟﾛｰﾄﾞ時にバッチ側で
'*                              企業機能か仕入先機能かの判断がつかないバグ修正 by 鈴木
'*  更新履歴　　　: Rev 12.5.17 GHF225(イートアンド専用)からのアップロード処理追加 by 土井
'*  　　　　　　　: Rev 13.12.27 InstrRevのバグ修正 by 吉村
'*  　　　　　　　: Rev 14.2.12  ファイルアップロード存在チェック追加
'*  　　　　　　　:              (発注アップロード同企業、店舗、年月日時分秒対応)  by tamura
'************************************************************************


dim agErrMsg
dim agErrCd
dim strFileNm
Dim WshNetwork		'ネットワークドライブオブジェクト
Dim agstrDriveName
Dim agstrLastFileNm

call Main

Sub Main()
dim wshShell		'オブジェクト

on error resume next
	'ファイル名取得
	strFileNm = Session("UploadFileName")
		
	'2001/07/31 ASP送信データアップロード(gaf060)用の関数を追加
	select case strFileNm
	case "gaf060"
		'gaf060用
		'保存先ﾌｫﾙﾀﾞの確認
'		if BuildTestDirectory = true then 
			'ファイルのアップロード
			if afUpload_gaf060 = true then
				call asDisplayMsg("正常に送信されました<br><br>注)&nbsp;売上･勤怠データの反映にはサーバーの混雑状況により多少時間がかかる場合があります<br>帳票等でデータが反映されていない場合はしばらくしてから再度確認してください")
			else
				call asDisplayMsg("送信に失敗しました")
				'call asDisplayMsg(err.description)			'デバッグ用メッセージ(上行と入れ替え) 
			end if
'		end if
	case "zaiko"
		'在庫ファイルのアップロード
		if afUpload2 = true then
			call asDisplayMsg("正常に送信されました<br><br>注)&nbsp;在庫データの反映にはサーバーの混雑状況により多少時間がかかる場合があります<br>帳票等でデータが反映されていない場合はしばらくしてから再度確認してください")
		else
			call asDisplayMsg("送信に失敗しました")
		end if
	case "jugyoin"
		'gmf670(従業員ダウンロード対応)
		if afUpload2 = true then
			Set wshShell = Server.CreateObject("WScript.Shell")
			wshShell.Run SERVER_EXEPATH & "gmf670.exe " & agstrLastFileNm & Right("        " & Session("LogonID"),8)
			Set wshShell=Nothing

			if err=0 then
				call asDisplayMsg("正常に送信されました")
			else
				call asDisplayMsg("データの更新に失敗しました")
			end if
		else
			if agErrMsg="" then
				agErrMsg=err.Description
				agErrCd=err.number
			end if
			call OutLog("") 
			call asDisplayMsg("送信に失敗しました")
		end if		
	case "tenpomenu"
		'店舗メニューUL
		if afUpload2 = true then
			Set wshShell = Server.CreateObject("WScript.Shell")
			'セッションIDの長さ(2),セッションID(20),ワーク作成日付(19),対象ファイル名
			wshShell.Run SERVER_EXEPATH & "gmp990.exe " & agstrLastFileNm & Right("        " & Session("LogonID"),8)
			Set wshShell=Nothing

			if err=0 then
				call asDisplayMsg("ファイルを送信しました<br><br>正常に更新されたかデータを確認してください<br>または結果メールを確認してください")
			else
				call asDisplayMsg("データの更新に失敗しました")
			end if
		else
			if agErrMsg="" then
				agErrMsg=err.Description
				agErrCd=err.number
			end if
			call OutLog("") 
			call asDisplayMsg("送信に失敗しました")
		end if
	case "tenpomenubumon"
		'店舗メニュー部門UL
		if afUpload2 = true then
			Set wshShell = Server.CreateObject("WScript.Shell")
			'セッションIDの長さ(2),セッションID(20),ワーク作成日付(19),対象ファイル名
			wshShell.Run SERVER_EXEPATH & "gmpc40.exe " & agstrLastFileNm & Right("        " & Session("LogonID"),8)
			Set wshShell=Nothing

			if err=0 then
				call asDisplayMsg("ファイルを送信しました<br><br>正常に更新されたかデータを確認してください<br>または結果メールを確認してください")
			else
				call asDisplayMsg("データの更新に失敗しました")
			end if
		else
			if agErrMsg="" then
				agErrMsg=err.Description
				agErrCd=err.number
			end if
			call OutLog("") 
			call asDisplayMsg("送信に失敗しました")
		end if
	case else
		'保存先ﾌｫﾙﾀﾞの確認
'		if BuildTestDirectory = true then 
			'ファイルのアップロード
			if afUpload2 = true then
				Set wshShell = Server.CreateObject("WScript.Shell")

				'gmf670(従業員ダウンロード対応)
				select case strFileNm
'				case "jugyoin"
'					'従業員データ更新
''					wshShell.Run SERVER_EXEPATH & "gmf670.exe " & ASPIT_TYPE & Session("ComType") & agstrLastFileNm
'					wshShell.Run SERVER_EXEPATH & "gmf670.exe " & agstrLastFileNm & Right("        " & Session("LogonID"),8)
				'gmf740(オーダブックダウンロード対応)
				case "orderbook"
					'オーダブックデータ更新
'					wshShell.Run SERVER_EXEPATH & "gmf740.exe " & ASPIT_TYPE & Session("ComType") & Right("00000000" & Session("ComCd"),8) & agstrLastFileNm
					wshShell.Run SERVER_EXEPATH & "gmf740.exe " & agstrLastFileNm & Right("        " & Session("LogonID"),8) & Session("Wk_ComType")
				case "M_Ksyokuzai"
					'企業食材データ更新
'					wshShell.Run SERVER_EXEPATH & "gmp520.exe " & ASPIT_TYPE & Session("ComType") & agstrLastFileNm
					wshShell.Run SERVER_EXEPATH & "gmp520.exe " & agstrLastFileNm & Right("        " & Session("LogonID"),8)
				case "M_Gsyokuzai"
					'業者食材データ更新
'					wshShell.Run SERVER_EXEPATH & "gmp530.exe " & ASPIT_TYPE & Session("ComType") & agstrLastFileNm
					wshShell.Run SERVER_EXEPATH & "gmp530.exe " & agstrLastFileNm & Right("        " & Session("LogonID"),8)
				'gaf290(予算データUL対応)
				case "yosan"
					'予算データ更新
'					wshShell.Run SERVER_EXEPATH & "gaf290.exe " & ASPIT_TYPE & Session("ComType") & Right("00000000" & Session("wk_ComCD"),8) & agstrLastFileNm
					wshShell.Run SERVER_EXEPATH & "gaf290.exe " & agstrLastFileNm & Right("        " & Session("LogonID"),8)
'				'(店舗メニューUL対応)
'				case "tenpomenu"
'					'セッションIDの長さ(2),セッションID(20),ワーク作成日付(19),対象ファイル名
'					'店舗メニュー
''					wshShell.Run SERVER_EXEPATH & "gmp990.exe " & ASPIT_TYPE & Session("ComType") & right("0" & len(session.SessionID),2) & right("00000000000000000000" & session.SessionID,20) & Session("CreateDate") & Right("00000000" & Session("wk_ComCD"),8) & agstrLastFileNm
'					wshShell.Run SERVER_EXEPATH & "gmp990.exe " & agstrLastFileNm & Right("        " & Session("LogonID"),8)
'				' gmf990 or gmfa70
'				' (店舗メニュー部門UL対応)
'				case "tenpomenubumon"
'					wshShell.Run SERVER_EXEPATH & "gmpc40.exe " & agstrLastFileNm & Right("        " & Session("LogonID"),8)
				' (業態)メニューマスタアップロード
				case "menu"
					wshShell.Run SERVER_EXEPATH & "gmpd80.exe " & agstrLastFileNm & Right("        " & Session("LogonID"), 8)
				'gaf410(売上データUL対応)
				case "uriage"
					'売上データ更新
'					wshShell.Run SERVER_EXEPATH & "gaf410.exe " & ASPIT_TYPE & Session("ComType") & Right("00000000" & Session("wk_ComCD"),8) & agstrLastFileNm
'					wshShell.Run SERVER_EXEPATH & "gaf410.exe " & ASPIT_TYPE & Session("ComType") & agstrLastFileNm
					wshShell.Run SERVER_EXEPATH & "gaf410.exe " & agstrLastFileNm & trim(Session("SessionZeiKbn"))
					
				'gbf130(勤怠予定データUL対応)
				case "kintaiyotei"
					'勤怠予定データ更新
					wshShell.Run SERVER_EXEPATH & "gbf130.exe " & agstrLastFileNm & Right("        " & Session("LogonID"),8)
				'gmf310(レシピマスタUL対応)
				case "recipe"
					'レシピマスタデータ更新
					wshShell.Run SERVER_EXEPATH & "GMPB30.exe " & agstrLastFileNm & Right("        " & Session("LogonID"),8)
				case "hattyu"
					'発注Fデータ更新
					wshShell.Run SERVER_EXEPATH & "GHP230.exe " & agstrLastFileNm & Right("        " & Session("LogonID"),8)
				case "tanaoroshi"
					'棚卸データ更新
					wshShell.Run SERVER_EXEPATH & "GGP320.exe " & agstrLastFileNm & Right("        " & Session("LogonID"),8)
				case "kihonsyokuzai"
					'M_基本食材データ更新
					wshShell.Run SERVER_EXEPATH & "gmpd00.exe " & agstrLastFileNm & Right("        " & Session("LogonID"),8)
				case "hattyu2"
					'発注Fデータ更新（イートアンド専用）
					wshShell.Run SERVER_EXEPATH & "GHP350.exe " & agstrLastFileNm & Right("        " & Session("LogonID"),8)
				end select	

				Set wshShell=Nothing

				if err=0 then
					'if strFileNm = "hattyu" then
					if strFileNm = "hattyu" or strFileNm = "hattyu2" then
						call asDisplayMsg("正常に送信されました<br><br>注)&nbsp;サーバーの混雑状況、アップしたデータ量により更新に10分以上かかる場合がございます")
					else
						call asDisplayMsg("正常に送信されました")
					end if
				else
					call asDisplayMsg("データの更新に失敗しました")
				end if
			else
				if agErrMsg="" then
					agErrMsg=err.Description
					agErrCd=err.number
				end if
				
				call OutLog("") 
				call asDisplayMsg("送信に失敗しました")
				'call asDisplayMsg(err.description)			'デバッグ用メッセージ(上行と入れ替え) 
			end if
'		end if	
	end select
	'共有ドライブを削除
'	WshNetwork.RemoveNetworkDrive agstrDriveName
'	Set WshNetwork = Nothing
End sub
%>

<%
function afUpload()
'************************************************************************
'*  関数名　　: function afUpload()
'*  版数　　　: 001
'*  機能概要　: ファイルのアップロード(ユニシスCOM使用版)
'*  引数　　　: 無し
'*  戻り値　　: True:成功  False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/06/28 Ver 001 版数を001とする  by 志藤
'*            : 2005/11/01 Rev 5.11.1 店舗メニュー部門UL追加対応 by 安倍
'*            : 2006/08/30 Rev 6.8.29 (業態)ﾒﾆｭｰUL追加対応 by 安倍
'*            : 2009/06/03 Rev 9.6.3  ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ方法の変更 by 北原
'*            : 2009/06/29 Rev 9.6.29 在庫ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ追加 by M.Iiduka
'*            : 2009/07/29 Rev 9.7.29 ユニシスCOM使用に戻す by 鈴木
'************************************************************************
dim objNTFile
dim strFile
dim strTemp
dim objfs
dim afFolderNm
dim strFromPath1
dim strToPath1
dim xPath
dim afFileDateNm

	afUpload = false
	
	'on error resume next
	
	afFolderNm = cfSetDatetime()
	afFileDateNm = left(afFolderNm,4) & Mid(afFolderNm,6,2) & Mid(afFolderNm,9,2) & Mid(afFolderNm,12,2) & Mid(afFolderNm,15,2) & right(afFolderNm,2)
'	afFolderNm = Session("LogonID") & Session("wk_ComCD") & Session("wk_BrcCD") & afFileDateNm

	afFolderNm = RIGHT("00000000" & cstr(session("wk_comcd")),8)  
	if strFileNm="tenpomenu" Or strFileNm = "tenpomenubumon" Or strFileNm = "menu" then
		afFolderNm = afFolderNm & right("0" & len(session.SessionID),2) & right("00000000000000000000" & session.SessionID,20) & replace(replace(replace(Session("CreateDate"),"/",""),":","")," ","") & Session("ComType") & ASPIT_TYPE
	else
		afFolderNm = afFolderNm & RIGHT("0000" & cstr(session("wk_brccd")),4) & afFileDateNm & Session("ComType") & ASPIT_TYPE
	end if
    if strFileNm = "syokuzai" or strFileNm = "syukka" or strFileNm = "order" then
		afFolderNm = "dat" & afFolderNm
	elseif strFileNm = "zaiko" then
		afFolderNm = "apzaiko" & afFolderNm
    else
		afFolderNm = "apcsv" & afFolderNm
	end if

	'****************
	' ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ
	'****************
	Dim bary
	Dim rc
	Dim cFso
	Dim xTempPath
	
	'2009/07/29 upd start by 鈴木
	'2009/06/03 del start by kita
	Set objNTFile = Server.CreateObject("IBFT.NTFile") 	
	objNTFile.Path = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm 
	objNTFile.FolderName = "." 
	objNTFile.FormName = "uploadFile1" 
	strFile = objNTFile.GetFileName
	'2009/06/03 del end   by kita 
	'2009/07/29 upd end   by 鈴木
   
	'2009/07/29 del start by 鈴木
    'Set cFso = Server.CreateObject("Scripting.FileSystemObject")
    'xTempPath = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm & "\"
    'if cFso.FolderExists(xTempPath) = false Then
    '    cFso.CreateFolder(xTempPath)
    'end if
	'
	'bary=Request.BinaryRead(Request.TotalBytes)
	'Set objNTFile = Server.CreateObject("BASP21")
	'
	'strFile=objNTFile.FormFileName(bary,"uploadFile1")
	'2009/07/29 del end   by 鈴木
	
	If strFile <> "" Then
		strTemp = Mid(strFile, InstrRev(strFile, "\"))
		If strTemp = strFile Then
			strFile = strTemp
		Else
			strFile = Mid(strFile, InstrRev(strFile, "\") + 1)
		End If
		if err <> 0 then
			set objNTFile = nothing
			exit function
		else
			objNTFile.Upload
		end if 
	end if   
	
	set objNTFile = nothing
	
    '---------------------------
    'ｱｯﾌﾟﾛｰﾄﾞﾌｧｲﾙのｺﾋﾟｰ・削除
    '---------------------------	
    Set objfs = Server.CreateObject("Scripting.FileSystemObject")
   
    if strFile <> "" and Session("UploadFileSavePath") <> "" then
		'一時ﾌｧｲﾙ指定
        strFromPath1 = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm & "\" & strFile
        
        '保存先ﾌｧｲﾙ指定
        xPath = PlusYen(Session("UploadFileSavePath"))
 '       if strFileNm = "syokuzai" or strFileNm = "syukka" or strFileNm = "order" then
'			strToPath1 = xPath & strFileNm & afFileDateNm & ".dat" 
'        else
'			strToPath1 = xPath & strFileNm & afFileDateNm & ".csv" 
'			agstrLastFileNm = strFileNm & afFileDateNm & ".csv" 
'		end if
	    ' ﾌｧｲﾙのｺﾋﾟｰ
'	    objfs.CopyFile strFromPath1,strToPath1
	    agstrLastFileNm = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm
'		Response.Write err.description
        if strFileNm = "syokuzai" or strFileNm = "syukka" or strFileNm = "order" then
			strToPath1 = agstrLastFileNm & "\" & strFileNm & afFileDateNm & ".dat" 
			objfs.CopyFile strFromPath1,strToPath1
			objfs.DeleteFile strFromPath1
'		else
'			strToPath1 = agstrLastFileNm & "\" & strFileNm & afFileDateNm & ".csv" 
		end if
		
		if strFileNm="zaiko" then	
			Dim oldFolderNm
			Dim newFolderNm
			Dim oldFileNm
			Dim newFileNm
			
			oldFolderNm = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm
			newFolderNm = replace(oldFolderNm,"apzaiko","zaiko")
			oldFileNm = oldFolderNm & "\" & strFile
			newFileNm = newFolderNm & "\" & "Zaiko" & afFileDateNm & ".cab"
	
			if not objfs.FolderExists(newFolderNm) then 
				objfs.CreateFolder(newFolderNm)	'指定ディレクトリの作成
			end if
			
			'newFileNm = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm & "\" & "Zaiko" & afFileDateNm & ".cab"
			objfs.CopyFile oldFileNm,newFileNm
			objfs.DeleteFile oldFileNm
		end if
		
'		Response.Write err.description
		if err <> 0 then
			agErrMsg = err.description
			agErrCd = ERR.NUMBER
			Response.Write agErrCd & strFromPath1
		else
			agErrMsg = "正常に送信されました"
			agErrCd = 0
		end if
		'ログの記録
'		call OutLog(strFromPath1) 
		if strFileNm = "syokuzai" or strFileNm = "syukka" or strFileNm = "order" then
			call OutLog(strToPath1) 
		else
			call OutLog(strFromPath1) 
		end if

		' ﾌｧｲﾙの削除
'		objfs.DeleteFile Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm & "\" & strFile
		
		'ﾌｫﾙﾀﾞの削除
'		objfs.DeleteFolder Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm 
	else
		afUpload = false
		set objfs = nothing
		exit function
	end if 

	set objfs = nothing
	
	if err = 0 then
		afUpload = true
	end if
	
end function
%>

<%
function afUpload2()
'************************************************************************
'*  関数名　　: function afUpload2()
'*  版数　　　: 001
'*  機能概要　: ファイルのアップロード(BASP使用版)
'*  引数　　　: 無し
'*  戻り値　　: True:成功  False:失敗
'*  備考　　　:
'*  更新履歴　: 2009/06/29 Ver001 版数を001とする by 鈴木
'*  　　　　　: Rev 13.12.27 InstrRevのバグ修正 by 吉村
'*  　　　　　: Rev 14.2.12  ファイルアップロード存在チェック追加
'*  　　　　　:              (発注アップロード同企業、店舗、年月日時分秒対応)  by tamura
'************************************************************************
dim objNTFile
dim strFile
dim strTemp
dim objfs
dim afFolderNm
dim strFromPath1
dim strToPath1
dim xPath
dim afFileDateNm
dim bary
dim rc
dim cFso
dim xTempPath

	afUpload2 = false
	
	'on error resume next
	
	afFolderNm = cfSetDatetime()
	afFileDateNm = left(afFolderNm,4) & Mid(afFolderNm,6,2) & Mid(afFolderNm,9,2) & Mid(afFolderNm,12,2) & Mid(afFolderNm,15,2) & right(afFolderNm,2)

	afFolderNm = RIGHT("00000000" & cstr(session("wk_comcd")),8)  
	if strFileNm="tenpomenu" Or strFileNm = "tenpomenubumon" Or strFileNm = "menu" then
		afFolderNm = afFolderNm & right("0" & len(session.SessionID),2) & right("00000000000000000000" & session.SessionID,20) & replace(replace(replace(Session("CreateDate"),"/",""),":","")," ","") & Session("ComType") & ASPIT_TYPE
	else
		afFolderNm = afFolderNm & RIGHT("0000" & cstr(session("wk_brccd")),4) & afFileDateNm & Session("ComType") & ASPIT_TYPE
	end if
    if strFileNm = "syokuzai" or strFileNm = "syukka" or strFileNm = "order" then
		afFolderNm = "dat" & afFolderNm
	elseif strFileNm = "zaiko" then
		afFolderNm = "apzaiko" & afFolderNm
    else
		afFolderNm = "apcsv" & afFolderNm
	end if

	'****************
	' ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ
	'****************
    Set cFso = Server.CreateObject("Scripting.FileSystemObject")
    xTempPath = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm & "\"
    if cFso.FolderExists(xTempPath) = false Then
        cFso.CreateFolder(xTempPath)
    else
	'2014/02/12 upd sta   by tamura   
        'フォルダが存在すれば、エラーとする
        exit function
	'2014/02/12 del end   by tamura
    end if
	
	bary=Request.BinaryRead(Request.TotalBytes)
	Set objNTFile = Server.CreateObject("BASP21")

	strFile=objNTFile.FormFileName(bary,"uploadFile1")
		
	If strFile <> "" Then
'		strTemp = Mid(strFile, InstrRev(strFile, "\"))
'		If strTemp = strFile Then
'			strFile = strTemp
'		Else
'			strFile = Mid(strFile, InstrRev(strFile, "\") + 1)
'		End If
		If InstrRev(strFile, "\") <> 0 Then
			If strFile <> Mid(strFile, InstrRev(strFile, "\")) Then
				strFile = Mid(strFile, InstrRev(strFile, "\") + 1)
			End If
		End If
		if err <> 0 then
			set objNTFile = nothing
			exit function
		else
			rc =objNTFile.FormSaveAs(bary,"uploadFile1", Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm & "\" & strFile)
		end if 
	end if   
	
	set objNTFile = nothing
	
    '---------------------------
    'ｱｯﾌﾟﾛｰﾄﾞﾌｧｲﾙのｺﾋﾟｰ・削除
    '---------------------------	
    Set objfs = Server.CreateObject("Scripting.FileSystemObject")
   
    if strFile <> "" and Session("UploadFileSavePath") <> "" then
		'一時ﾌｧｲﾙ指定
        strFromPath1 = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm & "\" & strFile
        
        '保存先ﾌｧｲﾙ指定
        xPath = PlusYen(Session("UploadFileSavePath"))
        
	    agstrLastFileNm = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm
        if strFileNm = "syokuzai" or strFileNm = "syukka" or strFileNm = "order" then
			strToPath1 = agstrLastFileNm & "\" & strFileNm & afFileDateNm & ".dat" 
			objfs.CopyFile strFromPath1,strToPath1
			objfs.DeleteFile strFromPath1
		end if
		
		if strFileNm="zaiko" then	
			Dim oldFolderNm
			Dim newFolderNm
			Dim oldFileNm
			Dim newFileNm
			
			oldFolderNm = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm
			newFolderNm = replace(oldFolderNm,"apzaiko","zaiko")
			oldFileNm = oldFolderNm & "\" & strFile
			newFileNm = newFolderNm & "\" & "Zaiko" & afFileDateNm & ".cab"
	
			if not objfs.FolderExists(newFolderNm) then 
				objfs.CreateFolder(newFolderNm)	'指定ディレクトリの作成
			end if
			
			objfs.CopyFile oldFileNm,newFileNm
			objfs.DeleteFile oldFileNm
		end if
		
		'エラーチェック
		if err <> 0 then
			agErrMsg = err.description
			agErrCd = ERR.NUMBER
			Response.Write agErrCd & strFromPath1
		else
			agErrMsg = "正常に送信されました"
			agErrCd = 0
		end if
		
		'ログの記録
		if strFileNm = "syokuzai" or strFileNm = "syukka" or strFileNm = "order" then
			call OutLog(strToPath1) 
		else
			call OutLog(strFromPath1) 
		end if

	else
		afUpload2 = false
		set objfs = nothing
		exit function
	end if 

	set objfs = nothing
	
	if err = 0 then
		afUpload2 = true
	end if
	
end function
%>

<%
function afUpload_gaf060()
'************************************************************************
'*  関数名　　: function afUpload_gaf060()
'*  版数　　　: 001
'*  機能概要　: ファイルのアップロード(ユニシスCOM使用版)(gaf060専用)
'*  引数　　　: 無し
'*  戻り値　　: True:成功  False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/07/31 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim objNTFile
dim strFile
dim strTemp
dim objfs
dim afFolderNm
dim strFromPath1
dim strToPath1
dim xPath
dim afcopyFlg
dim wshShell		'オブジェクト
dim apstrCommand	'VBに渡す引数 企業CD(8),店舗CD(4)
dim afFileDateNm
dim xSql
dim xTemp
dim xExeFlg

	afUpload_gaf060 = false
	
	on error resume next
	
	afFolderNm = cfSetDatetime()
	afFileDateNm = left(afFolderNm,4) & Mid(afFolderNm,6,2) & Mid(afFolderNm,9,2) & Mid(afFolderNm,12,2) & Mid(afFolderNm,15,2) & right(afFolderNm,2)
'	afFolderNm = Session("LogonID") & Session("wk_ComCD") & Session("wk_BrcCD") & afFileDateNm

	apstrCommand = RIGHT("00000000" & cstr(session("wk_comcd")),8)  
	apstrCommand = apstrCommand & RIGHT("0000" & cstr(session("wk_brccd")),4) & afFileDateNm & Session("ComType") & ASPIT_TYPE

		
'	if afcopyFlg=true then
	'---------------------------
	'ｱｯﾌﾟﾛｰﾄﾞﾌｧｲﾙのｺﾋﾟｰ・削除
	'---------------------------	
'		if strFile <> "" and Session("UploadFileSavePath") <> "" then
			'一時ﾌｧｲﾙ指定
'		    strFromPath1 = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm & "\" & strFile
'		    strFromPath1 = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & strFile
			    
		    '保存先ﾌｧｲﾙ指定
'		    xPath = PlusYen(Session("UploadFileSavePath"))
'			strToPath1 = xPath & "LocalMaster" & afFileDateNm & ".cab" 

		    ' ﾌｧｲﾙのｺﾋﾟｰ
	'	    objfs.CopyFile strFromPath1,strToPath1
			' ﾌｧｲﾙの削除
	'		objfs.DeleteFile Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm & "\" & strFile
			'ﾌｫﾙﾀﾞの削除
	'		objfs.DeleteFolder Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm 
'		end if 
'	end if

	if err <> 0 then
		exit function
	end if

	
	xSql = "SELECT 企業CD FROM Z_随時更新対象企業 WHERE 企業CD = " & ccur(Session("wk_ComCd"))
	Select case cfGetSearchData(xSql,xTemp,true)
	case SQL_SUCCESS
		'GAP070の実行
'		apstrCommand = RIGHT("00000000" & cstr(session("wk_comcd")),8)  
'		apstrCommand = apstrCommand & RIGHT("0000" & cstr(session("wk_brccd")),4) 
		xExeFlg=true
'		Set wshShell = Server.CreateObject("WScript.Shell")
	
		'動作環境判断用		2002/01/07	miyagi
'		wshShell.Run SERVER_EXEPATH & "GAP071.exe " & apstrCommand  
		
'		Set wshShell=Nothing
	case else
		xExeFlg=false
		'ﾃｰﾌﾞﾙに無い企業はｷｯｸしない(ﾊﾞｯﾁにて処理する)
	end select

'   afcopyFlg = false
	'****************
	' ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ
	'****************

	Set objNTFile = Server.CreateObject("IBFT.NTFile")
	Set objfs = Server.CreateObject("Scripting.FileSystemObject")
'		objNTFile.Path = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm 
	if xExeFlg=true then
		apstrCommand=Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\aplocal" & apstrCommand
	else
		apstrCommand=Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\local" & apstrCommand
	end if
	objNTFile.Path = apstrCommand
	objNTFile.FolderName = "."

	objNTFile.FormName = "uploadFile1"
	strFile = objNTFile.GetFileName
	afcopyFlg=false
	
	If strFile <> "" Then
		strTemp = Mid(strFile, InstrRev(strFile, "\"))
		If strTemp = strFile Then
			strFile = strTemp
		Else
			strFile = Mid(strFile, InstrRev(strFile, "\") + 1)
		End If
		if err <> 0 then
			afcopyFlg = false
		else
			objNTFile.Upload
			afcopyFlg = true
		end if 
	end if  
	
	if afcopyFlg=true then
		strFromPath1=apstrCommand & "\" & strFile
		strToPath1=apstrCommand & "\" & "LocalMaster" & afFileDateNm & ".cab"
	    objfs.CopyFile strFromPath1,strToPath1
		' ﾌｧｲﾙの削除
		objfs.DeleteFile strFromPath1
	end if
	
	set objNTFile = nothing
	set objfs = nothing

	if xExeFlg=true then
		Set wshShell = Server.CreateObject("WScript.Shell")
	
		'動作環境判断用		2002/01/07	miyagi
		wshShell.Run SERVER_EXEPATH & "GAP070.exe " & apstrCommand  
		
		Set wshShell=Nothing
	end if
				
	if err <> 0 then
		exit function
	end if

	afUpload_gaf060 = true

	Call csSetCookie	
%>
<script Language="JavaScript">
<!--
	csSetCookie("", "<% = format(Now,"yyyymmdd") & format(now,"hhnnss") %>");
//-->
</script>
<%
end function
%>

<%
function BuildTestDirectory()
'************************************************************************
'*  関数名　　: BuildTestDirectory 
'*  版数　　　: 001
'*  機能概要　: ディレクトリのチェック
'*  引数　　　: 無し
'*  戻り値　　: True:成功  False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/06/29 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim FSO
dim xPath
dim xCreatePath
dim i
Dim xTimeFlg		'ネットワークドライブ作成成功フラグ
Dim xTime			'時間カウント変数
Dim xCnt			'トライ回数カウント変数
Dim xSec			'ネットワークドライブ接続トライ間隔(秒)
Dim xTryCnt			'ネットワークドライブ接続トライ回数
Dim xChkFlg

	BuildTestDirectory = False
		
	On Error Resume Next
	'ネットワークドライブの作成
	Set WshNetwork = CreateObject("WScript.Network")
	xTimeFlg = false
	xCnt = 0
	xTime = Now	
	xSec = 10
	xTryCnt = 3
	do
		err.clear
		if cdate(xTime) =< cdate(now) then
			xTime = dateadd("s",xSec,Now)			'xSec秒おきにトライ
			If GetUnusedDrive(LOAD_DRIVE, agstrDriveName) = True Then
				'共有ドライブ作成
				WshNetwork.MapNetworkDrive agstrDriveName,LOAD_NETWORKPATH,,LOAD_USER,LOAD_PASSWORD
				if err=0 then
				'作成成功
					xTimeFlg = true
				end if
			else
				if cint(xCnt) = cint(xTryCnt) then		'計xTryCnt回しても駄目な時はエラー
					call asDisplayMsg ("只今サーバーが込み合っています。しばらくしてからもう一度行ってください。")
					exit function
				end if
				xCnt = xCnt + 1
			end if
		end if
	loop while xTimeFlg = false
	Set FSO = Server.CreateObject("Scripting.FileSystemObject")
	xPath = Session("UploadFileSavePath")
	xPath = PlusYen(xPath)

	'指定フォルダの存在チェック(なければ作成)
	if not FSO.FolderExists(xPath) then
		xCreatePath = ""
		xCnt = 0
		xChkFlg = false
		for i=1 to len(xPath)
			if mid(xPath,i,2) = "\\" then
				xCnt = xCnt + 1
				xChkFlg = true
			end if
			if xChkFlg = true then
				if xCnt = 1 then
				'ドライブチェック
					if not FSO.DriveExists(xCreatePath) then
						call asDisplayMsg ("サーバーに指定ドライブが用意されていません。<br>システム管理者にご連絡下さい。")
						set FSO = nothing
						exit function
					end if
				else
				'フォルダチェック。なければ作成
					if not FSO.FolderExists(xCreatePath) then 
						FSO.CreateFolder(xCreatePath)	'指定ディレクトリの作成
					end if
				end if
				xChkFlg = false
			end if
			xCreatePath = xCreatePath & mid(xPath,i,1)
		next
	end if

	if err.number <> 0 then
		call asDisplayMsg(err.description)
		set FSO = nothing
		exit function
	end if
	
	set FSO = nothing	

	BuildTestDirectory = True	
end function
%>

<%
function PlusYen(xPath)
'************************************************************************
'*  関数名　　: function PlusYen(xPath)
'*  版数　　　: 001
'*  機能概要　: \を\\に変える
'*  引数　　　: xPath:パス
'*  戻り値　　: 変換後パス
'*  備考　　　:
'*  更新履歴　: 2001/09/28 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim i
Dim xTemp

	PlusYen = ""
	if right(xPath,1) <> "\" then
		xPath = xPath & "\"
	end if
	xTemp = ""
	for i=1 to len(xPath)
		if mid(xPath,i,1) = "\" then
			xTemp = xTemp & mid(xPath,i,1) & "\"
		else
			xTemp = xTemp & mid(xPath,i,1)
		end if
	next
	PlusYen = xTemp
end function
%>

<%
Sub asDisplayMsg(apstrMsg)
'************************************************************************
'*  関数名　　: asDisplayMsg 
'*  版数　　　: 001
'*  機能概要　: ﾒｯｾｰｼﾞ文作成
'*  引数　　　: apstrMsg:ﾒｯｾｰｼﾞ文
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/06/28 Ver 001 版数を001とする  by 志藤
'*            : 2005/11/01 Rev 5.11.1 店舗メニュー部門UL追加対応 by 安倍
'*            : 2006/08/30 Rev 6.8.29 (業態)ﾒﾆｭｰUL追加対応 by 安倍
'*  更新履歴　: 2009/06/29 Rev 9.6.29 在庫ﾌｧｲﾙｱｯﾌﾟﾛｰﾄﾞ追加 by M.Iiduka
'************************************************************************

%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%
select case strFileNm
case "syokuzai","order","jugyoin","orderbook","M_Ksyokuzai","M_Gsyokuzai","tenpomenu","tenpomenubumon","recipe","kihonsyokuzai","menu" %>
	<link rel="StyleSheet" type="text/css" href="../common/ss_gm.css"><%
case "syukka"%>
	<link rel="StyleSheet" type="text/css" href="../common/ss_gj.css"><%
case "kintaiyotei"%>
	<link rel="StyleSheet" type="text/css" href="../common/ss_gb.css"><%
case "hattyu"%>
	<link rel="StyleSheet" type="text/css" href="../common/ss_gh.css"><%
case "hattyu2"%>
	<link rel="StyleSheet" type="text/css" href="../common/ss_gh.css"><%
case "tanaoroshi","zaiko"%>
	<link rel="StyleSheet" type="text/css" href="../common/ss_gg.css"><%
case else%>
	<link rel="StyleSheet" type="text/css" href="../common/ss_ga.css"><%
end select%>
<SCRIPT Language="JavaScript">
<!--
	history.forward();		//ブラウザの戻るボタンを無効化
-->
</SCRIPT>
</head>
<body>
	<table width=100% height=100%>
	<tr><td align=center valign=center>
		<strong><font color="red"><%=apstrMsg%></font></strong>
	</td></tr></table>
</body>
</html>
<%
end sub
%>

<%
Function RecordCnt(FilePath)
'************************************************************************
'*  関数名　　: Function RecordCnt() 
'*  版数　　　: 001
'*  機能概要　: レコードカウントの取得
'*  引数　　　: FilePath:対象ファイルのパス
'*  戻り値　　: レコード数
'*  備考　　　:
'*  更新履歴　: 2001/06/28 Ver 001 版数を001とする  by 志藤
'************************************************************************
dim RowCount
dim DatCount
dim TextData
dim Amari
dim FSO
dim TextStream
dim File

'	on error resume next
	
	RecordCnt = 0
	
	'レコードカウントの取得
	Set FSO = Server.CreateObject("Scripting.FileSystemObject")

	Set File = FSO.GetFile(FilePath)
	
	IF ERR.NUMBER <> 0 THEN 
		agErrMsg = err.description
		agErrCd = ERR.NUMBER
		exit function
	end if
	
	'ファイルOPEN
	Set TextStream = File.OpenAsTextStream(1)

	IF ERR.NUMBER <> 0 THEN 
		agErrMsg = err.description
		agErrCd = ERR.NUMBER
		exit function
	end if
	
	'行数の初期化
	RowCount = 0
	'最終行まで読み込む
	Do While Not TextStream.AtEndOfStream
		RowCount = RowCount + 1				'行数のカウントアップ
		TextData = TextStream.ReadLine 'NewLine	'次の行へ進む
	Loop
	DatCount = RowCount \ 3
	Amari	 = RowCount mod 3
	if Amari <> 0 then
	DatCount = DatCount + 1
	end if 
	
	select case strFileNm
	case "syukka","syokuzai"
		RecordCnt = DatCount
	case "order"
		RecordCnt = RowCount-2
	case else
		RecordCnt = RowCount-1
	end select
	
	'ファイルCLOSE
	TextStream.Close
end function
%>
<%
Function OutLog(FilePath)
'************************************************************************
'*  関数名　　: Function OutLog() 
'*  版数　　　: 001
'*  機能概要　: L_ﾃﾞｰﾀ送受信にログを排出
'*  引数　　　: FilePath:対象ファイルのパス
'*  戻り値　　: True:成功  False:失敗
'*  備考　　　:
'*  更新履歴　: 2001/06/28 Ver 001 版数を001とする  by 志藤
'************************************************************************
Dim apintRecCont
dim apRcdCnt
dim xStr
dim xKubun

	OutLog = false
	
on error resume next

	select case strFileNm
	case "syokuzai"
		xKubun = 1
	case "syukka"
		xKubun = 2
'	case "tenpomenu"
	case else
		xKubun = 9
	end select
	
	if FilePath<>"" then
		'レコードカウントの取得
		apRcdCnt = RecordCnt(FilePath)
	else
		apRcdCnt=-1
	end if
	
	'データベース接続
	call cfConnectDatabase

	xStr = " INSERT INTO L_ﾃﾞｰﾀ送受信 (" & _
		   " 仕入先CD" & _
		   ",ﾕｰｻﾞID" & _
		   ",処理区分" & _
		   ",処理時間" & _
		   ",処理ｽﾃｰﾀｽ" & _
		   ",処理MSG" & _
		   ",ﾚｺｰﾄﾞ件数" & _
		   ") VALUES (" & _
		   "" & Session("WK_ComCD") & _
		   ",'" & Session("LogonID") & "'" & _
		   "," & xKubun & _
		   ",'" & cfSetDatetime() & "'" & _
		   "," & agErrCd & _
		   ",'" & agErrMsg & "'" & _
		   "," & apRcdCnt & ")"

	objConn.execute xStr,apintRecCont

	If ERR.NUMBER = 0 Then
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,apintRecCont,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	Else
		'ｴﾗｰﾛｸﾞ
		Call csInsLog(0,xStr,0,ERR.NUMBER,ERR.DESCRIPTION,FALSE)
	End If

	'データベース接続解除
	call cfCloseDatabase
	
	if err = 0 then
		OutLog = true
	end if
end Function
%>

<%
Function GetUnusedDrive(xChoseDrive,xResultDrive)
'************************************************************************
'*  関数名　　: Function GetUnusedDrive() 
'*  版数　　　: 001
'*  機能概要　: 空きドライブを取得
'*  引数　　　: xChoseDrive 初回検索時指定ドライブ("X:")
'*  　　　　　: xResultDrive 検索結果ドライブ("X:")
'*  戻り値　　: True:成功 False:失敗
'*  備考　　　: xChoseDriveは空文字でも可
'*  更新履歴　:
'************************************************************************
Dim FS               'FileSystemObject
Dim i
Dim xDrive(20)

    GetUnusedDrive = False
    xResultDrive = ""
    Set FS = Server.CreateObject("Scripting.FileSystemObject")
    
    If xChoseDrive <> "" And Len(xChoseDrive) = 2 Then
    '指定ドライブを検索
        If Not FS.DriveExists(xChoseDrive) Then
            xResultDrive = xChoseDrive
            Set FS = Nothing
            GetUnusedDrive = True
            Exit Function
        End If
    End If
    
    xDrive(0) = "O:"
    xDrive(1) = "P:"
    xDrive(2) = "Q:"
    xDrive(3) = "R:"
    xDrive(4) = "S:"
    xDrive(5) = "T:"
    xDrive(6) = "U:"
    xDrive(7) = "V:"
    xDrive(8) = "W:"
    xDrive(9) = "X:"
    xDrive(10) = "Y:"
    xDrive(11) = "Z:"
    xDrive(12) = "F:"
    xDrive(13) = "G:"
    xDrive(14) = "H:"
    xDrive(15) = "I:"
    xDrive(16) = "J:"
    xDrive(17) = "K:"
    xDrive(18) = "L:"
    xDrive(19) = "M:"
    xDrive(20) = "N:"

    For i = 0 To UBound(xDrive, 1)
        If Not FS.DriveExists(xDrive(i)) Then
            xResultDrive = xDrive(i)
            Set FS = Nothing
            GetUnusedDrive = True
            err.clear
            Exit Function
        End If
    Next
    Set FS = Nothing
End Function
%>
