<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../tmf310/const.asp"-->
<%
'************************************************************************
'*  ファイル名  : uploadhistory_ajax_search.asp
'*  機能概要    : 検索処理時のajax処理
'*  備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 22.1.21  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
	Dim apstrLogName		'ログ出力用名称
	Dim apintPhase
	Dim apintSyoriMode
	Dim apStrSyoriTime		'実行日時
	Dim apIntSyoriId		'L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_ﾚｼﾋﾟ 処理ID
	Dim apintDefault_ErrCd	'エラーコード
	
	Dim xListTbl()
	
	
	'■ 定数宣言
	'L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_ﾚｼﾋﾟ用
	Const P_CON_JIKONITIJI = 0			'実行日時
	Const P_CON_KIGYOCD = 1				'企業CD
	Const P_CON_USERID = 2				'ﾕｰｻﾞID
	Const P_CON_SYORISTATUS = 3			'処理ｽﾃｰﾀｽ
	Const P_CON_TAISYO_RECIPESU = 4		'対象ﾚｼﾋﾟ数
	Const P_CON_SYORI_RECIPESU = 5		'処理ﾚｼﾋﾟ数
	Const P_CON_ERR_RECIPESU = 6		'ｴﾗｰﾚｼﾋﾟ数
	Const P_CON_FILENM = 7				'送信ﾌｧｲﾙ名
	Const P_CON_BACKUP_FILENM = 8		'ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名
	Const P_CON_ERR_FILENM = 9			'ｴﾗｰﾌｧｲﾙ名
	Const P_CON_SYORIID = 10			'処理ID
	
	'主処理
	Call asMain

	
Sub asMain

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not(cfSessionCheck_t) Then
		Response.End
	End If
	
	
	'--------------------------------------------------
	' DB接続
	'--------------------------------------------------
	If cfConnectDatabase = False Then
		Response.End
	End If
	
	
	'POSTされた値を取得
	Call asRequestSet
		
	'--------------------------------------------------------
	' 返却データ作成
	'--------------------------------------------------------
	Response.Clear()
	Response.ContentType = "text/html"
	Response.Charset = "Shift_JIS"
	
	
	Select Case apintPhase
		Case P_CON_SHORI_MODE_UPLOAD
			'■アップロード初期画面
			if apintDefault_ErrCd = SQL_SUCCESS then
				call asUploadHtml
			else
				call asUploadHistoryErrorHtml
			end if
		Case P_CON_SHORI_MODE_UPLOAD_HISTORY
			'■アップロード履歴画面
			'L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_ﾚｼﾋﾟ 取得
			if afGetUploadF() = false then
				asUploadHistoryErrorHtml
				exit sub
			end if
			'ｱｯﾌﾟﾛｰﾄﾞ履歴画面表示
			if apintDefault_ErrCd = SQL_SUCCESS then
				call asUploadHistoryHtml
			else
				call asUploadHistoryErrorHtml
			end if
	End Select
	
	
	'--------------------------------------------------
	' DB接続解除
	'--------------------------------------------------
	Call cfCloseDatabase
	
End Sub
%>

<%
Sub asUploadHtml
'************************************************************************
'*	ファイル名	: Sub asUploadHtml
'*	版数		: 001
'*	機能概要	: アップロード
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
<iframe src="upload_iframe.asp?hidPhase=0" name="ifra_Upload" scrolling="no" frameborder="0" width="100%" height="70px" marginheight="0" marginwidth="0" framespacing="0">
	<input type="hidden" name="hidPhase" 	id="hidPhase" value="0">
	<input type="hidden" name="hidLogName" 	id="hidUploadIframeLogName"    value="<%=apstrLogName%>">
</iframe>
<form id="idUpLoadProgress" name="frmUpLoadProgress" action="uploadhistory_ajax_search.asp" method="post">
	<input type="hidden" name="hidPhase" 		id="hidPhase" 					value="1">
	<input type="hidden" name="hidLogName" 		id="hidUpLoadProgressLogName"   value="<%=apstrLogName%>">
	<input type="hidden" name="hidSyoriMode" 	id="hidSyoriMode" 				value="1">
</form>
<%
End Sub
%>


<%
Sub asUploadHistoryHtml
'************************************************************************
'*  ファイル名  : Sub asUploadHistoryHtml
'*  機能概要    : アップロード履歴
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 22.1.20  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
	Dim xIdx
	Dim reloadFlg
	
'On Error Resume Next
	
	reloadFlg = True
	
	'横幅設定
	Dim xWidth1
	Dim xWidth2
	Dim xWidth3
	Dim xWidth4
	Dim xWidth5
	Dim xWidth6
	Dim xWidth7
	Dim xWidth8
	Dim xWidthTotal
	xWidth1 = 80
	xWidth2 = 150
	xWidth3 = 80
	xWidth4 = 100
	xWidth5 = 90
	xWidth6 = 90
	xWidth7 = 90
	xWidth8 = 90
	xWidthTotal = xWidth1 + xWidth2 + xWidth3 + xWidth4 + xWidth5 + xWidth6 + xWidth7 + xWidth8
%>
<form id="frmULDL" name="frmULDL" action="uploadhistory_ajax_search.asp" method="post">
	<table width="<%=xWidthTotal%>px" align="center">
	<tr>
		<td class="cell_right">
			直近100件分を表示
		</td>
	</tr>
	<tr>
		<td>
			<table width="100%" class="tbl_radius tbl_shadow tbl_border" align="center">
			<colgroup>
				<col width="<%=xWidth1%>px">
				<col width="<%=xWidth2%>px">
				<col width="<%=xWidth3%>px">
				<col width="<%=xWidth4%>px">
				<col width="<%=xWidth5%>px">
				<col width="<%=xWidth6%>px">
				<col width="<%=xWidth7%>px">
				<col width="<%=xWidth8%>px">
			</colgroup>
			<tr>
				<td class="common_search_cell_header cell_center">ULﾌｧｲﾙ</td>
				<td class="common_search_cell_header cell_center">実行日時</td>
				<td class="common_search_cell_header cell_center">実行ﾕｰｻﾞID</td>
				<td class="common_search_cell_header cell_center">処理ｽﾃｰﾀｽ</td>
				<td class="common_search_cell_header cell_center">対象ﾚｼﾋﾟ数</td>
				<td class="common_search_cell_header cell_center">処理ﾚｼﾋﾟ数</td>
				<td class="common_search_cell_header cell_center">ｴﾗｰﾚｼﾋﾟ件数</td>
				<td class="common_search_cell_header cell_center">ｴﾗｰ情報</td>
			</tr>
			<%For xIdx = 0 To ubound(xListTbl,2)%>
			<%
			'リロード解除判断
			If (CInt(xListTbl(P_CON_SYORISTATUS,xIdx)) >= 100) And (CLng(xListTbl(P_CON_SYORIID,xIdx)) = apIntSyoriId) Then
				reloadFlg = false
			End If
			%>
			<tr>
				<td class="cell_field_even cell_center">
					<%If xListTbl(P_CON_BACKUP_FILENM,xIdx) <> "" then%>
					<a onclick="asUploadHistoryLayer_DownloadFile(<%= Trim(CStr(xListTbl(P_CON_SYORIID,xIdx)))%>, 1); return false;" href="javascript:void(0)"><%=xListTbl(P_CON_FILENM,xIdx)%></a>
					<%Else%>
					&nbsp;
					<%End If%>
				</td>
				<td class="cell_field_even cell_center"><%=xListTbl(P_CON_JIKONITIJI,xIdx)%></td>
				<td class="cell_field_even cell_center"><%=xListTbl(P_CON_USERID,xIdx)%></td>
				<%'処理ステータス%>
				<%If CInt(xListTbl(P_CON_SYORISTATUS,xIdx)) < 100 Then%>
				<td class="cell_field_even cell_center font_color_blue">処理中(<%=xListTbl(P_CON_SYORISTATUS,xIdx)%>/5)</td>
				<%ElseIf CInt(xListTbl(P_CON_SYORISTATUS,xIdx)) = 100 Then%>
				<td class="cell_field_even cell_center">正常終了</td>
				<%ElseIf CInt(xListTbl(P_CON_SYORISTATUS,xIdx)) = 101 Then%>
				<td class="cell_field_even cell_center font_color_red">ｴﾗｰﾃﾞｰﾀあり</td>
				<%ElseIf CInt(xListTbl(P_CON_SYORISTATUS,xIdx)) = 102 Then%>
				<td class="cell_field_even cell_center font_color_red">ﾌｫｰﾏｯﾄｴﾗｰ</td>
				<%Else%>
				<td class="cell_field_even cell_center font_color_red">異常終了</td>
				<%End If%>
				<%'レシピ数%>
				<td class="cell_field_even cell_right"><%If CInt(xListTbl(P_CON_SYORISTATUS,xIdx)) < 100 Then%>&nbsp;<%Else%><%=xListTbl(P_CON_TAISYO_RECIPESU,xIdx)%><%End If%></td>
				<td class="cell_field_even cell_right"><%If CInt(xListTbl(P_CON_SYORISTATUS,xIdx)) < 100 Then%>&nbsp;<%Else%><%=xListTbl(P_CON_SYORI_RECIPESU,xIdx)%><%End If%></td>
				<td class="cell_field_even cell_right"><%If CInt(xListTbl(P_CON_SYORISTATUS,xIdx)) < 100 Then%>&nbsp;<%Else%><%=xListTbl(P_CON_ERR_RECIPESU,xIdx)%><%End If%></td>
				<%'エラーファイル%>
				<td class="cell_field_even cell_center">				
					<%If Trim(CStr(xListTbl(P_CON_ERR_FILENM,xIdx))) <> "" Then%>
					<img src="images/ix_leaf.gif" id="btnErrData" alt="エラー情報" style="width:16px;height:20px;" class="img_button" onclick="asUploadHistoryLayer_DownloadFile(<%= Trim(CStr(xListTbl(P_CON_SYORIID,xIdx)))%>, 2)" WIDTH="14" HEIGHT="18">
					<%Else%>
					&nbsp;
					<%End If%>
				</td>
			</tr>
			<%Next%>
			</table>
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidPhase" 		id="hidPhase" 					value="1">
	<input type="hidden" name="hidLogName" 		id="hidAttacheHistoryLogName"   value="<%=apstrLogName%>">
	<input type="hidden" name="hidSyoriMode" 	id="hidSyoriMode" 				value="1">
	<input type="hidden" name="intSyoriId" 		id="intSyoriId"	 				value="<%=apIntSyoriId%>">
	<input type="hidden" name="strSyoriTime" 	id="strSyoriTime" 				value="<%=apStrSyoriTime%>">
	<input type="hidden" name="hidReloadFlg" 	id="hidReloadFlg" 				value="<%If reloadFlg Then%>1<%End If%>">
</form>
<%'ファイルダウンロード用フォーム%>
<form name="frmUploadHistoryLayer_FileDownload" action="uploadhistory_fileDL.asp" method="post">
    <input type="hidden" name="hidLogName"      id="hidUploadHistoryLayer_FileDownloadLogName"   value="<%=apstrLogName%>">
    <input type="hidden" name="hidShoriID"      id="idUploadHistoryLayer_FileDownload_ShoriID"   value="">
    <input type="hidden" name="hidFileKubun"    id="idUploadHistoryLayer_FileDownload_FileKubun" value="">
</form>
<%if reloadFlg and apIntSyoriId <> 0 then%>
<script Language="JavaScript">
<!--
$("#idUploadLayer").show();
asUploadHistorySetTimeout();
-->
</script>
<%end if%>
<%
end sub


Function asUploadSyori
'************************************************************************
'*	ファイル名	: Sub asUploadSyori
'*	版数		: 001
'*	機能概要	: アップロード処理
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
	Dim strFileNm
	Dim agintStartMode

	Dim objNTFile
	Dim strFile
	Dim strTemp
	Dim objfs
	Dim afFolderNm
	Dim strFromPath1
	Dim afFileDateNm
	Dim bary
	Dim rc
	Dim cFso
	Dim xTempPath

On Error Resume Next

	asUploadSyori = False
	
	
	'ファイル名取得
	strFileNm = Session("UploadFileName")

	
	afFolderNm   = cfSetDatetime()
	afFileDateNm = Left(afFolderNm,4) & Mid(afFolderNm,6,2) & Mid(afFolderNm,9,2) & Mid(afFolderNm,12,2) & Mid(afFolderNm,15,2) & Right(afFolderNm,2)

	afFolderNm = Right("00000000" & CStr(session("wk_comcd")),8)
	afFolderNm = afFolderNm & Right("0000" & CStr(session("wk_brccd")),4) & afFileDateNm & Session("ComType") & ASPIT_TYPE
	afFolderNm = "apcsv" & afFolderNm

	'****************
	' ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ
	'****************
	Set cFso  = Server.CreateObject("Scripting.FileSystemObject")
	xTempPath = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm & "\"
	If cFso.FolderExists(xTempPath) = False Then
		cFso.CreateFolder(xTempPath)
	End If

	bary = Request.BinaryRead(Request.TotalBytes)
	Set objNTFile = Server.CreateObject("BASP21")

	strFile = objNTFile.FormFileName(bary,"uploadFile1")
	agintStartMode = objNTFile.Form(bary,"hidStartMode")

	If strFile <> "" Then
		strTemp = Mid(strFile, InstrRev(strFile, "\"))
		If strTemp = strFile Then
			strFile = strTemp
		Else
			strFile = Mid(strFile, InstrRev(strFile, "\") + 1)
		End If
		If err <> 0 Then
			Set objNTFile = Nothing
			apintDefault_ErrCd = SQL_NG
			Exit Function
		Else
			rc = objNTFile.FormSaveAs(bary,"uploadFile1", Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm & "\" & strFile)
		End If
	End If

	Set objNTFile = Nothing

	'---------------------------
	'ｱｯﾌﾟﾛｰﾄﾞﾌｧｲﾙのｺﾋﾟｰ・削除
	'---------------------------
	Set objfs = Server.CreateObject("Scripting.FileSystemObject")

	If strFile <> "" Then
		'一時ﾌｧｲﾙ指定
		strFromPath1 = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm & "\" & strFile
		
		'エラーチェック
		If err <> 0 Then
			apintDefault_ErrCd = SQL_NG
			Exit Function
		Else
			agErrMsg = "正常に送信されました"
			agErrCd  = 0
		End If

		'ログの記録
		Call OutLog(strFromPath1)

	Else
		asUploadSyori = False
		Set objfs = Nothing
		apintDefault_ErrCd = SQL_NG
		Exit Function
	End If

	Set objfs = Nothing

	If err = 0 Then
		asUploadSyori = True
	End If

End Function


Sub asRequestSet
'************************************************************************
'*	ファイル名	: Sub asRequestSet
'*	機能概要	: リクエスト値のセット
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
	'フェーズフラグ取得
	apintDefault_ErrCd = SQL_SUCCESS
	apintPhase         = CInt(Trim(CStr(Request("hidPhase"))))
	apstrLogName 	   = cfRequestToCStr("hidLogName")
	apintSyoriMode     = CInt(Trim(CStr(Request("hidSyoriMode"))))
	If request("strSyoriTime") <> "" Then
		apStrSyoriTime = cfRequestToCStr("strSyoriTime")
	Else
		apStrSyoriTime = cfSetDatetime()
	End If
	apIntSyoriId       = cfRequestToCLng("intSyoriId", 0)
End Sub


Function afGetUploadF()
'************************************************************************
'*  関数名      : afGetUploadF 
'*  機能概要    : L_ﾚｼﾋﾟｱｯﾌﾟﾛｰﾄﾞFより処理ｽﾃｰﾀｽを取得
'*  引数        : 無し
'*  戻り値      : True:処理成功 False:処理失敗
'*  備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'*              : Rev 22.1.21  No.266 ASPIT食の安心・FC・その他機能のマルチブラウザ対応（優先度：低）（s-1138） by 吉村
'************************************************************************
	Dim xSql
	Dim xListCnt
	Dim xParameterList
	Dim xFso
	Dim xBasePath
	Dim xFilePath
	Dim xIdx

	
	afGetUploadF = False
	
	Set xParameterList = New ParameterList
	
	'SQL文	
	xSql = ""
	xSql = xSql & "SELECT TOP 100 実行日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , ﾕｰｻﾞID"
	xSql = xSql & "     , 処理ｽﾃｰﾀｽ"
	xSql = xSql & "     , 対象ﾚｼﾋﾟ数"
	xSql = xSql & "     , 処理ﾚｼﾋﾟ数"
	xSql = xSql & "     , ｴﾗｰﾚｼﾋﾟ数"
	xSql = xSql & "     , 送信ﾌｧｲﾙ名"
	xSql = xSql & "     , ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名"
	xSql = xSql & "     , IsNull(ｴﾗｰﾌｧｲﾙ名, '') AS ｴﾗｰﾌｧｲﾙ名"
	xSql = xSql & "     , 処理ID"
	xSql = xSql & "  FROM L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_ﾚｼﾋﾟ "
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)
	xSql = xSql & " ORDER BY 実行日時 desc"
	'SQL実行
	Select Case cfMkArraySearchData_Param(xSql, xParameterList, xListCnt, xListTbl, "afGetUploadF(uploadhistory_ajax_search.asp):Action3", apstrLogName, apblnConst_DebugMode)
		Case SQL_NG
			apintDefault_ErrCd = SQL_NG
			Exit Function
		Case SQL_DATA_NONE,SQL_DATA_DEL
			apintDefault_ErrCd = SQL_DATA_NONE
			Exit Function
		Case SQL_SUCCESS
		    On Error Resume Next
		    Set xFso = CreateObject("Scripting.FileSystemObject")
		    xBasePath = Server.MapPath(G_CON_ALIAS_FILE_BACKUP) & "\"
		    For xIdx = 0 To ubound(xListTbl,2)
		        If xListTbl(P_CON_BACKUP_FILENM,xIdx) <> "" then
		            xFilePath = xBasePath & Trim(CStr(xListTbl(P_CON_BACKUP_FILENM,xIdx)))
		            If Not xFso.FileExists(xFilePath) Then
		                xListTbl(P_CON_BACKUP_FILENM,xIdx) = ""
		            End If
		        End If
		        If xListTbl(P_CON_ERR_FILENM,xIdx) <> "" then
		            xFilePath = xBasePath & Trim(CStr(xListTbl(P_CON_ERR_FILENM,xIdx)))
		            If Not xFso.FileExists(xFilePath) Then
		                xListTbl(P_CON_ERR_FILENM,xIdx) = ""
		            End If
		        End If
		    Next
		    Set xFso = Nothing
	End Select
	
	'正常終了
	afGetUploadF = True
	
End Function


Sub asAttacheAddHtml
'************************************************************************
'*	ファイル名	: Sub asAttacheAddHtml
'*	機能概要	: 添付資料
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
<form id="frmULDL" name="frmULDL" action="default.asp" method="post">
	<table class="tbl_radius tbl_shadow divCommand cell_noborder">
	<tr>
		<td>
			<table width="90%" align="center">
			<colgroup>
				<col width="120px">
				<col width="*">
			</colgroup>
			<tr>
				<td colspan="2">			
					<div class="common_search_div_title">
						<div class="common_search_divArrow" style="float: left;">&gt;&gt;</div>
						<div style="float: left;">添付資料</div>
						<img src="<% = G_CON_IMG_BTN_CLOSE_LAYER %>" id="imgULDLSubClose" alt="閉じる" class="PopupCloser img_right img_button" />
					</div>
					<br>
				</td>
			</tr>
			<tr>
				<td class="common_search_cell_header cell_left" nowrap>
					ファイル
				</td>
				<td>
					<%If apintSyoriMode = "3" Then%>
					<input type="file" name="uploadFile1" style="width:300px">
					<%Else%>
					<input type="file" name="uploadFile1" style="width:300px">
					<%End If%>
				</td>
			</tr>
			<tr>
				<td class="cell_right" colspan="2">
					&nbsp;
				</td>
			</tr>
			<tr>
				<td class="cell_center" colspan="2">
					<%If apintSyoriMode = "3" Then%>
					<img src="<%= P_CON_IMG_BTN_SUB_ADD %>" class="divLinkClass" id="btnDelData" alt="削除" onclick="asDelTemp();">
					&nbsp;
					<img src="<%= P_CON_IMG_BTN_SUB_DOWNLOAD %>" class="divLinkClass" id="btnDownloadData" alt="ダウンロード" onclick="asDownload();">
					&nbsp;
					<%End If%>
					<img src="<%= P_CON_IMG_BTN_SUB_ADD %>" class="divLinkClass" id="btnResetData" alt="登録" onclick>
				</td>
			</tr>
			</table>
		</td>
	</tr>
	</table>
</form>
<%
End Sub


Sub asUploadHistoryErrorHtml
'************************************************************************
'*	ファイル名	: Sub asUploadHistoryErrorHtml
'*	機能概要	: アップロード履歴エラー時表示処理
'*	備考		:
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
<table width="90%" class="tbl_radius tbl_shadow cell_noborder cell_center" align="center">
<tr>
	<td align="center">
		<font color="red"><strong>
			<%
			Select Case apintDefault_ErrCd
				Case SQL_DATA_NONE
					Response.Write(MSG_INF007)
				Case Else
					Response.Write(MSG_ERR001)
			End Select
			%>
		<br></strong></font>
	</td>
</tr>
<tr><td>&nbsp;</td></tr>
<tr><td>&nbsp;</td></tr>
</table>
<%
End Sub
%>

