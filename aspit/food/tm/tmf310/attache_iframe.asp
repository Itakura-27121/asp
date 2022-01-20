<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>

<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../tmf310/const.asp"-->
<!--#INCLUDE FILE="../tmf310/attache_iframe_js.asp"-->
<%
'************************************************************************
'*  ファイル名  : attache_iframe.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
	Dim apintPhase				'フェーズ
	Dim apstrLogName			'ログ出力用名称
	Dim apintAttacheSonzaiFlg	'添付存在フラグ
	Dim aplngGyotaiCd			'選択業態CD
	Dim aplngTenpoCd			'選択店舗CD
	Dim apstrMenuCd				'選択ﾒﾆｭｰCD
	Dim apstrTaisyobi			'画面対象日
	Dim apstrRecipeKbn			'レシピ区分
	Dim apstrOldNewKbn			'新旧区分
	Dim strFile					'アップロードファイル名
	Dim apstrCopyFilePath		'コピーファイル名
	Dim apstrTempPath
	Dim apintDefault_ErrCd
	Dim aplngSeiTenpoCd
	Dim apintGyotaiTenpoTransitionFlg
	
	Dim apstrMessage
	
	'主処理
	Call asMain
	
Sub asMain
	
	'--------------------------------------------------
	' 引継値取得
	'--------------------------------------------------
	apintPhase            = CInt(Trim(CStr(Request("hidPhase"))))
	apstrLogName 		  = cfRequestToCStr("hidLogName")
	aplngGyotaiCd         = cfRequestToCStr("hidSelGyotaiCd")
	aplngTenpoCd          = cfRequestToCStr("hidSelTenpoCd")
	apstrMenuCd           = cfRequestToCStr("hidSelMenuCd")
	apintAttacheSonzaiFlg = cfRequestToCStr("hidAttacheSonzaiFlg")
	apstrTaisyobi         = cfRequestToCStr("hidTaisyobi")
	apstrRecipeKbn        = cfRequestToCStr("hidRecipeKbn")
	apstrOldNewKbn        = cfRequestToCStr("hidOldNewKbn")
	strFile				  = cfRequestToCStr("hidUploadFile1")
	apintGyotaiTenpoTransitionFlg = cfRequestToCInt("hidGyotaiTenpoTransitionFlg",0)
	apintDefault_ErrCd    = 0

	
	'セッションチェック
	If Not cfSessionCheck_t() Then
		Response.End()
	End If
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
			
	
	'--------------------------------------------------
	' モード別処理
	'--------------------------------------------------
	Select Case Trim(apintPhase) 
		Case P_CON_SHORI_MODE_ATTACHE
			'★初期表示★
			if aplngTenpoCd <> "0" and apintGyotaiTenpoTransitionFlg = 0 then
				'表示順より店舗CD取得
				if afGetTenpoIdx() = false then
					apintDefault_ErrCd = 99
					Call apDispHtml
					Exit Sub
				end if
			else
				aplngSeiTenpoCd = aplngTenpoCd
			end if
			'添付ﾌｧｲﾙ存在時のみ'ULファイル名取得
			If CInt(apintAttacheSonzaiFlg) = "1" Then
				If afGetULFileName() = False Then
					apintDefault_ErrCd = 99
					Call apDispHtml
					Exit Sub
				End If
			End If
			
			'画面表示
			Call asSyokiAttacheHtml
		
		Case P_CON_SHORI_MODE_ATTACHE_DELETE
			'★添付資料削除処理★		
			'▼▼▼トランザクション開始▼▼▼
			objConn.BeginTrans
			'データ削除
			If afDelMenuRecipeAttacheMaster() = False Then
				apintDefault_ErrCd = 99
				Call apDispHtml
				Exit Sub
			End If
			
			'ファイル削除
			if afDelAttacheFile() = false then
				Call apDispHtml
				'ﾛｰﾙﾊﾞｯｸ
				objConn.RollbackTrans
				Exit Sub
			end if
			
			'***** ｺﾐｯﾄ *****
			objConn.CommitTrans
			'▲▲▲トランザクション終了▲▲▲
			
			'画面表示
			Call apDispHtml
		
		Case Else
			'★送信画像押下時処理
			'ファイルアップロード
			If afUploadSyori = False Then				
				Call apDispHtml
				Exit Sub
			End If			
			'M_ﾒﾆｭｰﾚｼﾋﾟ添付登録
			If afInsMenuRecipeAttache() = False Then
				apintDefault_ErrCd = 99
				Call apDispHtml
				Exit Sub
			End If
			
			'画面表示
			Call apDispHtml
			
	End Select
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
End Sub


Function afGetULFileName()
'************************************************************************
'*  関数名		: afGetULFileName()
'*  機能概要	: ULされたファイル名を取得する
'*  引数		: なし
'*  戻り値		: なし
'*  備考		: レシピマスタ
'*  更新履歴  	: Rev 13.5.30 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xParameterList
	
On Error Resume Next
	
	afGetULFileName = False
	
	'SQL文生成
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "SELECT 添付ﾌｧｲﾙ名"
	xSql = xSql & "  FROM M_ﾒﾆｭｰﾚｼﾋﾟ添付"
	xSql = xSql & " WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)
	if aplngSeiTenpoCd <> "0" then
		xSql = xSql & "   AND 業態CD = 0 "
	else
		xSql = xSql & "   AND 業態CD = ? "
		Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)
	end if
	xSql = xSql & "   AND 店舗CD = ? "
	Call xParameterList.AddNumeric(aplngSeiTenpoCd, 4, 0)
	xSql = xSql & "   AND ﾒﾆｭｰCD = ?"
	Call xParameterList.AddVarchar(apstrMenuCd, 20)
	'SQL実行
	Select Case cfGetSearchData_Param(xSql, xParameterList,strFile, "afGetULFileName(attache_iframe.asp)", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			Exit Function
		Case SQL_DATA_NONE
			Exit Function
	End Select
	
	'正常終了
	afGetULFileName = True
	
End Function



Function afDelMenuRecipeAttacheMaster()
'************************************************************************
'*  関数名		: afDelMenuRecipeAttacheMaster()
'*  版数		: 001
'*  機能概要	: 添付ファイルの削除を行う
'*  引数		: なし
'*  戻り値		: なし
'*  備考		: レシピマスタ
'*  更新履歴  	: Rev 13.5.30 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xCnt

On Error Resume Next

	afDelMenuRecipeAttacheMaster = False
	
	'SQL文生成
	Set xParameterList = New ParameterList
	xSql = ""
	xSql = xSql & "DELETE "
	xSql = xSql & "  FROM M_ﾒﾆｭｰﾚｼﾋﾟ添付 "
	xSql = xSql & " WHERE 企業CD = ? "
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)
	if aplngTenpoCd <> "0" then
		xSql = xSql & "   AND 業態CD = 0"
	else
		xSql = xSql & "   AND 業態CD = ? "
		Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)
	end if
	xSql = xSql & "   AND 店舗CD = ? "
	Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)
	xSql = xSql & "   AND ﾒﾆｭｰCD = ?"
	Call xParameterList.AddVarchar(apstrMenuCd, 20)
	'SQL実行
	If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afDelMenuRecipeAttacheMaster(attache_iframe.asp)", apstrLogName, apblnConst_DebugMode)) Then
		Set xParameterList = Nothing
		Exit Function
	End If
	
	'正常終了
	afDelMenuRecipeAttacheMaster = True

End Function

Function afDelAttacheFile()
'************************************************************************
'*  関数名		: afDelAttacheFile()
'*  版数		: 001
'*  機能概要	: 添付ファイルの削除を行う
'*  引数		: なし
'*  戻り値		: なし
'*  備考		: レシピマスタ
'*  更新履歴  	: Rev 13.5.30 新規作成 by tamura
'************************************************************************
	Dim xstrFileNm
	Dim xDirectory
	Dim xKakutyosiIka
	Dim FSO				'FileSystemObject
	
On Error Resume Next

	afDelAttacheFile = False
	
	'拡張子以下を取得
	xKakutyosiIka = strFile
	If InstrRev(xKakutyosiIka, ".") <> 0 Then
		If xKakutyosiIka <> Mid(xKakutyosiIka, InstrRev(xKakutyosiIka, ".")) Then
			xKakutyosiIka = Mid(xKakutyosiIka, InstrRev(xKakutyosiIka, ".") + 1)
		End If
	End If
	If xKakutyosiIka <> "" Then
		xKakutyosiIka = "." & xKakutyosiIka
	End If

	xstrFileNm = Session("PROCID") & "_" & Right("00000000" & CStr(session("wk_comcd")),8)
	xstrFileNm = xstrFileNm & Right("0000" & CStr(aplngGyotaiCd),4) & Right("0000" & CStr(aplngTenpoCd),4) & Right("00000000000000" & CStr(apstrMenuCd),14)
	xstrFileNm = xstrFileNm & xKakutyosiIka
	
	xDirectory = Server.MapPath(G_CON_ALIAS_FILE_BACKUP)
	
	Set FSO = CreateObject("Scripting.FileSystemObject")
	'ファイル存在チェック
	If not FSO.FileExists(xDirectory & "\" & xstrFileNm) Then
		afDelAttacheFile = True
		Exit Function
	End If
	
	FSO.deleteFile xDirectory & "\" & xstrFileNm
	set FSO = nothing
	
	'正常終了
	afDelAttacheFile = True

End Function



Function afUploadSyori
'************************************************************************
'*	ファイル名	: afUploadSyori
'*	機能概要	: アップロード処理
'*	備考		:
'*  更新履歴　　: Rev 12.10.22  新規作成 by tamura
'************************************************************************
	Dim objNTFile
	Dim objfs
	Dim strFromPath1
	Dim afFileDateNm
	Dim bary
	Dim rc
	Dim cFso
	Dim xFolderNm
	Dim fsize

	afUploadSyori = False
	
	on error resume next
		
	'****************
	' ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ
	'****************
	
	'webサーバにファイル保存のためのフォルダ作成
	xFolderNm   = cfSetDatetime()
	afFileDateNm = Left(xFolderNm,4) & Mid(xFolderNm,6,2) & Mid(xFolderNm,9,2) & Mid(xFolderNm,12,2) & Mid(xFolderNm,15,2) & Right(xFolderNm,2)
	
	xFolderNm = Right("00000000" & CStr(session("wk_comcd")),8)
	xFolderNm = xFolderNm & Right("0000" & CStr(session("wk_brccd")),4) & afFileDateNm & Session("ComType") & ASPIT_TYPE
	xFolderNm = "apcsv" & xFolderNm

	
	Set cFso  = Server.CreateObject("Scripting.FileSystemObject")
	apstrTempPath = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderNm & "\"

	bary = Request.BinaryRead(Request.TotalBytes)
	Set objNTFile = Server.CreateObject("BASP21")
	
	strFile = objNTFile.FormFileName(bary,"uploadFile1")
	fsize = objNTFile.FormFileSize(bary,"uploadFile1")

	'1M以上はエラーとする
	if fsize > 1048576 then
		apintDefault_ErrCd = 2
		exit function
	end if
	'空ファイルチェック
	If fsize = 0 Then
		apintDefault_ErrCd = 3
		Set objNTFile = Nothing
		Exit Function
	End If
	
	'フォルダがなければ作成
	If cFso.FolderExists(apstrTempPath) = False Then
		cFso.CreateFolder(apstrTempPath)
	End If

	'ファイル名だけを抜き取る処理
	If strFile <> "" Then
		If InstrRev(strFile, "\") <> 0 Then
			If strFile <> Mid(strFile, InstrRev(strFile, "\")) Then
				strFile = Mid(strFile, InstrRev(strFile, "\") + 1)
			End If
		End If
		If err <> 0 Then
			apintDefault_ErrCd = 99
			call csOutputSqlLogError("afUploadSyori","afUploadSyori(attache_iframe.asp):Act1 Err:" & err & " ErrDescription:" & err.Description)
			Set objNTFile = Nothing
			Exit Function
		End If
		'ファイルアップロード
		rc = objNTFile.FormSaveAs(bary,"uploadFile1", Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & xFolderNm & "\" & strFile)
	End If

	If err <> 0 Then
		apintDefault_ErrCd = 99
		call csOutputSqlLogError("afUploadSyori","afUploadSyori(attache_iframe.asp):Act2 Err:" & err & " ErrDescription:" & err.Description)
		Exit Function
	End If
	
	Set objNTFile = Nothing

	'---------------------------
	'ｱｯﾌﾟﾛｰﾄﾞﾌｧｲﾙのｺﾋﾟｰ・削除
	'---------------------------
	
	'アップロードファイルの拡張子以下取得
	Dim xKakutyosiIka
	xKakutyosiIka = strFile
	If InstrRev(xKakutyosiIka, ".") <> 0 Then
		If xKakutyosiIka <> Mid(xKakutyosiIka, InstrRev(xKakutyosiIka, ".")) Then
			xKakutyosiIka = Mid(xKakutyosiIka, InstrRev(xKakutyosiIka, ".") + 1)
		End If
	End If

	If xKakutyosiIka <> "" Then
		xKakutyosiIka = "." & xKakutyosiIka
	End If
	
	'バックアップファイル名 (プログラムファイル名 + _ + 企業CD + 業態CD + 店舗CD + ﾒﾆｭｰCD)
	apstrCopyFilePath = Session("PROCID") & "_" & Right("00000000" & CStr(session("wk_comcd")),8)
	apstrCopyFilePath = apstrCopyFilePath & Right("0000" & CStr(aplngGyotaiCd),4) & Right("0000" & CStr(aplngTenpoCd),4) & Right("00000000000000" & CStr(apstrMenuCd),14) 
	apstrCopyFilePath = apstrCopyFilePath & xKakutyosiIka
	
	If strFile = "" Then
		apintDefault_ErrCd = 4
		Exit Function
	End If
	
	'バックアップ先にファイルコピー
	cFso.CopyFile apstrTempPath & strFile, Server.MapPath(G_CON_ALIAS_FILE_BACKUP) & "\" & apstrCopyFilePath

	If err <> 0 Then
		apintDefault_ErrCd = 99
		call csOutputSqlLogError("afUploadSyori","afUploadSyori(attache_iframe.asp):Act3 Err:" & err & " ErrDescription:" & err.Description)
		Exit Function
	End If
	
	'正常終了
	afUploadSyori = True
	
End Function



Function afInsMenuRecipeAttache
'************************************************************************
'*	ファイル名	: afInsMenuRecipeAttache
'*	機能概要	: M_ﾒﾆｭｰﾚｼﾋﾟ添付登録処理
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
	Dim xSql
	Dim xParameterList
	Dim xCnt
	
On Error Resume Next
	
	afInsMenuRecipeAttache = False

	'SQL文生成
	Set xParameterList = New ParameterList	
	xSql = ""
	xSql = xSql & "INSERT INTO M_ﾒﾆｭｰﾚｼﾋﾟ添付 "
	xSql = xSql & "( 企業CD"
	xSql = xSql & ", 業態CD"
	xSql = xSql & ", 店舗CD"
	xSql = xSql & ", ﾒﾆｭｰCD"
	xSql = xSql & ", 新旧区分"
	xSql = xSql & ", 添付ﾌｧｲﾙ名"
	xSql = xSql & ", ﾕｰｻﾞID"
	xSql = xSql & ", 更新日付"
	xSql = xSql & ")"
	xSql = xSql & "VALUES"
	xSql = xSql & "( ?"
	Call xParameterList.AddNumeric(clng(Session("wk_ComCD")), 8, 0)
	if aplngTenpoCd <> "0" then
		xSql = xSql & ", 0"
	else
		xSql = xSql & ", ?"
		Call xParameterList.AddNumeric(aplngGyotaiCd, 4, 0)
	end if
	xSql = xSql & ", ?"
	Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)
	xSql = xSql & ", ?"
	Call xParameterList.AddVarchar(apstrMenuCd, 20)
	xSql = xSql & ", 0"
	xSql = xSql & ", ?"
	Call xParameterList.AddVarchar(strFile, 200)
	xSql = xSql & ", ?"
	Call xParameterList.AddVarchar(CStr(Session("LogonID")), 8)
	xSql = xSql & ", ?"
	Call xParameterList.AddVarchar(cfSetDatetime(), 19)
	xSql = xSql & ")"
	'SQL実行
	If xSql <> "" Then
		If Not(cfExecSql_Param(xSql, xParameterList, xCnt, "afInsMenuRecipeAttache(attache_iframe.asp):insert", apstrLogName, apblnConst_DebugMode)) Then
			'ｴﾗｰﾁｪｯｸ
			Set xParameterList = Nothing
			Exit Function
		End If
	End If
	
	'正常終了
	afInsMenuRecipeAttache = True
	
End Function



Sub asSyokiAttacheHtml()
'************************************************************************
'*  関数名      : Sub asSyokiAttacheHtml() 
'*  機能概要    : 
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'CSS読み込み
Call csIncludeCommonCssHtmlHeader()
'Javascript読込
Call asCreateJavascriptHtml_AttacheIframe
%>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS%>">
<link rel="StyleSheet" type="text/css" href="tmf310.css?Rev=22.1.20">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>

<form enctype="multipart/form-data" id="idAttache" name="frmAttache" action="attache_iframe.asp?hidPhase=2&hidSelGyotaiCd=<%=aplngGyotaiCd%>&hidSelTenpoCd=<%=aplngSeiTenpoCd%>&hidSelMenuCd=<%=apstrMenuCd%>&hidLogName=<%=apstrLogName%>" method="post">
	
	<table width="90%" align="center">
	<tr>
		<td>
			<table width="100%" align="center">
			<colgroup>
				<col width="120px">
				<col width="*">
			</colgroup>
			<tr>
				<td class="upload_header cell_center">
					ファイル
				</td>
				<td class="cell_field cell_left" nowrap>
					<%If CInt(apintAttacheSonzaiFlg) = "1" Then%>
					<input type="text" name="uploadFile1" id="uploadFile1" style="width:300px;" value="<%=strFile%>" onKeyPress="return submitStop(event);">
					<input type="button" name="btnAttacheDelete" id="btnAttacheDelete" value="削　除" onclick="asAttacheLayer_FileDelete()">
					<%Else%>
					<input type="file" name="uploadFile1" id="uploadFile1" style="width:300px;" onKeyPress="return submitStop(event);">
					<%End If%>
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td style="height:35px; text-align:right; vertical-align:bottom;width:100%" nowrap>
			<table>
			<tr>
			<td>
			<img src="<%= P_CON_IMG_BTN_SYOHININFODL %>" class="divLinkClass" id="btnSyohinInfoDownloadData" name="btnSyohinInfoDownloadData" alt="商品情報ダウンロード" onclick="asSyohinInfoDownload();" style="display:none;">
			</td>
			<td>&nbsp;</td>
			<td>
			<%If CInt(apintAttacheSonzaiFlg) = "1" Then%>
			<img src="<%= P_CON_IMG_BTN_ATTACHEDL %>" class="divLinkClass" id="btnAttacheDownloadData" name="btnAttacheDownloadData" alt="添付ダウンロード" onclick="asAttacheLayer_DownloadFile();" >
			<%Else%>
			<img src="<%= P_CON_IMG_BTN_REGIST %>" class="divLinkClass" id="btnAttacheUploadData" name="btnAttacheUploadData" alt="登録" onclick="asChkTemp()" >
			<%End If%>
			</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
	
</form>
<%'商品情報ダウンロード用フォーム%>
<form id="idDownloadSyohinInfo" name="frmDownloadSyohinInfo" action="attache_syohininfo_download.asp" target="_self" method="post">
	<input type="hidden" name="hidSelGyotaiCd" id="hidSyohinInfoSelGyotaiCd" value="<%=aplngGyotaiCd%>">
	<input type="hidden" name="hidSelTenpoCd"  id="hidSyohinInfoSelTenpoCd"  value="<%=aplngSeiTenpoCd%>">
	<input type="hidden" name="hidSelMenuCd"   id="hidSyohinInfoSelMenuCd"   value="<%=apstrMenuCd%>">
	<input type="hidden" name="hidMenuKbn"     id="hidSyohinInfoMenuKbn"     value="0">
	<input type="hidden" name="hidPhase"       id="hidSyohinInfoPhase"       value="<%=P_CON_SHORI_MODE_SYOHIN_INFO_DOWNLOAD%>">
	<input type="hidden" name="hidTaisyobi"    id="hidSyohinInfoTaisyobi"    value="<%=apstrTaisyobi%>">
	<input type="hidden" name="hidRecipeKbn"   id="hidSyohinInfoRecipeKbn"   value="<%=apstrRecipeKbn%>">
	<input type="hidden" name="hidOldNewKbn"   id="hidSyohinInfoOldNewKbn"   value="<%=apstrOldNewKbn%>">
	<input type="hidden" name="hidLogName"     id="hidSyohinInfoLogName"   	 value="<%=apstrLogName%>">
</form>
<%'添付資料削除用フォーム%>
<form id="frmAttacheLayer_FileDelete" name="frmAttacheLayer_FileDelete" action="attache_iframe.asp" target="_self" method="post">
	<input type="hidden" name="hidSelGyotaiCd" id="hidFileDeleteSelGyotaiCd" value="<%=aplngGyotaiCd%>">
	<input type="hidden" name="hidSelTenpoCd"  id="hidFileDeleteSelTenpoCd"  value="<%=aplngSeiTenpoCd%>">
	<input type="hidden" name="hidSelMenuCd"   id="hidFileDeleteSelMenuCd"   value="<%=apstrMenuCd%>">
	<input type="hidden" name="hidMenuKbn"     id="hidFileDeleteMenuKbn"     value=0>
	<input type="hidden" name="hidUploadFile1" id="hidFileDeleteUploadFile1" value="<%=strFile%>">
	<input type="hidden" name="hidPhase"       id="hidFileDeletePhase"       value="<%=P_CON_SHORI_MODE_ATTACHE_DELETE%>">
	<input type="hidden" name="hidLogName"     id="hidFileDeleteLogName" 	 value="<%=apstrLogName%>">
</form>
<%'添付資料ダウンロード用フォーム%>
<form name="frmAttacheLayer_FileDownload" action="attache_fileDL.asp" method="post">
	<input type="hidden" name="hidSelGyotaiCd" id="hidfileDLSelGyotaiCd" value="<%=aplngGyotaiCd%>">
	<input type="hidden" name="hidSelTenpoCd"  id="hidfileDLSelTenpoCd"  value="<%=aplngSeiTenpoCd%>">
	<input type="hidden" name="hidSelMenuCd"   id="hidfileDLSelMenuCd"   value="<%=apstrMenuCd%>">
	<input type="hidden" name="hidLogName"     id="hidFileDeleteLogName" value="<%=apstrLogName%>">
</form>
</body>
</html>
<%
End Sub

sub apDispHtml
'************************************************************************
'*  ファイル名  : function apDispHtml
'*  機能概要    : 画面表示
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
Response.Charset = "Shift_JIS"
%>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<meta http-equiv="Pragma" content="no-cache">
<meta http-equiv="Cache-Control" content="no-cache">
<meta http-equiv="Expires" content="0">
<%
'CSS読み込み
Call csIncludeCommonCssHtmlHeader()
'Javascript読込
Call asCreateJavascriptHtml_AttacheIframe
%>
<link rel="StyleSheet" type="text/css" href="<%= TA_CSS%>">
<link rel="StyleSheet" type="text/css" href="tmf310.css?Rev=22.1.20">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>
<table class="tbl_radius tbl_shadow divCommand cell_noborder" style="width:100%;">
<tr>
<td>
<table width="90%" align="center">
<colgroup>
	<col width="120px">
	<col width="*">
</colgroup>

<tr>
	<td align="center">
		<font color="red"><strong>
			<%
			Select Case apintDefault_ErrCd
				Case 0
					if Trim(apintPhase)  <> P_CON_SHORI_MODE_ATTACHE_DELETE then
						Response.Write(MSG_INF001)
					else
						Response.Write(MSG_INF012)
					end if
				Case 2
					Response.Write("アップロード可能なファイルのサイズは１Mまでです。")
				Case 3
					Response.Write("空ファイルはアップロードできません。")
				Case 4
					Response.Write("ファイルが存在しません。")
				Case 10
					Response.Write(apstrMessage)
				Case 90
					Response.Write(MSG_INF007)
				Case Else
					Response.Write(MSG_ERR001)
			End Select
			%>
		<br></strong></font>
		</td>
	</tr>
	</table>
	</td>
</tr>
</table>

<script type="text/javascript">
<!--
	var xDispMaxCnt = parent.$("#selMenuMeisai_DisplayCount").val();
	var xPage = parent.$("#selMenuMeisai_Page").val();
	parent.$("#hidPageHoukou").val(1);
	parent.$("#hidRecNum").val(xDispMaxCnt * (xPage - 2));
	parent.asMeisaiSearchAjax(<%=P_CON_SHORI_MODE_MEISAI_TANITU%>,1);

// -->
</script>

	</td>
</tr>
</table>
</form>
</body>
</html>
<%
End Sub

Function afGetTenpoIdx()
'************************************************************************
'*	関数名		: afGetTenpoIdx 
'*	機能概要	: 店舗CDを取得
'*	引数		: 
'*	戻り値		: True:成功、False:失敗
'*	備考		:
'*  更新履歴　　: Rev 13.5.30  新規作成 by tamura
'************************************************************************
Dim xSql
Dim xParameterList
	
	afGetTenpoIdx = false
	
	Set xParameterList = New ParameterList
	
	xSql = ""
	xSql = xSql & " SELECT"
	xSql = xSql & "     表示店舗CD "
	xSql = xSql & " FROM"
	xSql = xSql & "     MT_店舗選択表示 "
	xSql = xSql & " WHERE"
	xSql = xSql & "     ﾛｸﾞｵﾝ企業CD = ?"
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)	'企業CD
	xSql = xSql & " AND 表示順 = ?"
	Call xParameterList.AddNumeric(aplngTenpoCd, 4, 0)			'店舗CD

	'SQL実行
	Select Case cfGetSearchData_Param(xSql, xParameterList, aplngSeiTenpoCd,"afGetTenpoIdx(attache_iframe.asp)", apstrLogName, apblnConst_DebugMode)
	Case SQL_NG,SQL_DATA_NONE,SQL_DATA_DEL
		'ｴﾗｰﾁｪｯｸ
		Set xParameterList = Nothing
		Exit Function
	End Select
	
	afGetTenpoIdx = true
	
End Function
%>