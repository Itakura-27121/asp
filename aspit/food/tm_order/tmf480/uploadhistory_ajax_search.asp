<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include_core.asp"-->
<!--#INCLUDE FILE="../../../food/common_t/vbs_html.asp"-->		<% '共通HTML定義ファイル %>
<!--#INCLUDE FILE="../../../food/common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../tmf480/const.asp"-->
<%
'************************************************************************
'*  ファイル名	: uploadhistory_ajax_search.asp
'*  機能概要	: 検索処理時のajax処理
'*  備考		: 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
	Dim apintPhase
	Dim apintSyoriMode
	Dim apStrSyoriTime		'実行日時
	Dim apIntSyoriId		'処理ID
	Dim apintDefault_ErrCd	'エラーコード
	
	Dim xListTbl()

	'主処理
	Call asMain

	
Sub asMain

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
	If Not cfValidateSessionConnection() Then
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
		
	'--------------------------------------------------
	' ユーザー操作履歴出力
	'--------------------------------------------------
	Select Case apintPhase
		Case P_CON_SHORI_MODE_UPLOAD
            Call csCollectOperationLog("アップロードレイヤ表示")
		Case P_CON_SHORI_MODE_UPLOAD_HISTORY
            Call csCollectOperationLog("アップロード履歴レイヤ表示")
	End Select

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
			'L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_企業食材 取得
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
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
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
'*	ファイル名	: Sub asUploadHistoryHtml
'*	版数		: 001
'*	機能概要	: アップロード履歴
'*	備考		:
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'************************************************************************
	Dim xIdx
	Dim reloadFlg
	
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
	xWidth1 = 100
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
				<td class="cell_header2 cell_center">ULﾌｧｲﾙ</td>
				<td class="cell_header2 cell_center">実行日時</td>
				<td class="cell_header2 cell_center">実行ﾕｰｻﾞID</td>
				<td class="cell_header2 cell_center">処理ｽﾃｰﾀｽ</td>
				<td class="cell_header2 cell_center">対象件数</td>
				<td class="cell_header2 cell_center">処理件数</td>
				<td class="cell_header2 cell_center">ｴﾗｰ件数</td>
				<td class="cell_header2 cell_center">ｴﾗｰ情報</td>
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
				<td class="cell_field_even cell_right"><%If CInt(xListTbl(P_CON_SYORISTATUS,xIdx)) < 100 Then%>&nbsp;<%Else%><%=xListTbl(P_CON_TAISYO_KENSU,xIdx)%><%End If%></td>
				<td class="cell_field_even cell_right"><%If CInt(xListTbl(P_CON_SYORISTATUS,xIdx)) < 100 Then%>&nbsp;<%Else%><%=xListTbl(P_CON_SYORI_KENSU,xIdx)%><%End If%></td>
				<td class="cell_field_even cell_right"><%If CInt(xListTbl(P_CON_SYORISTATUS,xIdx)) < 100 Then%>&nbsp;<%Else%><%=xListTbl(P_CON_ERR_KENSU,xIdx)%><%End If%></td>
				<%'エラーファイル%>
				<td class="cell_field_even cell_center">				
					<%If Trim(CStr(xListTbl(P_CON_ERR_FILENM,xIdx))) <> "" AND CInt(xListTbl(P_CON_SYORISTATUS,xIdx)) <> 100 Then%>
					<img src="<%= G_CON_IMG_BTN_FILE %>" id="btnErrData" alt="エラー情報" style="width:16px;height:20px;" class="img_button" onclick="asUploadHistoryLayer_DownloadFile(<%= Trim(CStr(xListTbl(P_CON_SYORIID,xIdx)))%>, 2)" WIDTH="14" HEIGHT="18">
					<%Else%>
					&nbsp;
					<%End If%>
				</td>
			</tr>
			<%Next%>
			</table>
		</td>
	</tr>
	<input type="hidden" name="hidPhase" 		id="hidPhase" 					value="1">
	<input type="hidden" name="hidLogName" 		id="hidAttacheHistoryLogName"   value="<%=apstrLogName%>">
	<input type="hidden" name="hidSyoriMode" 	id="hidSyoriMode" 				value="1">
	<input type="hidden" name="intSyoriId" 		id="intSyoriId"	 				value="<%=apIntSyoriId%>">
	<input type="hidden" name="strSyoriTime" 	id="strSyoriTime" 				value="<%=apStrSyoriTime%>">
	<input type="hidden" name="hidReloadFlg" 	id="hidReloadFlg" 				value="<%If reloadFlg Then%>1<%End If%>">
</form>
<%'ファイルダウンロード用フォーム%>
<form name="frmUploadHistoryLayer_FileDownload" action="uploadhistory_fileDL.asp" method="post">
    <%'セッションチェック用hidden項目%>
	<%Call csSessionCheck_hiddenHtml()%>
	<input type="hidden" name="hidLogName" 		id="hidUploadHistoryLayer_FileDownloadLogName"   value="<%=apstrLogName%>">
	<input type="hidden" name="hidShoriID" 		id="idUploadHistoryLayer_FileDownload_ShoriID" 	 value>
	<input type="hidden" name="hidFileKubun" 	id="idUploadHistoryLayer_FileDownload_FileKubun" value>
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
'*	機能概要	: アップロード処理
'*  引数        : 無し
'*  戻り値      : True:正常時、False:異常時
'*	備考		:
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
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

On Error Resume Next    'Upload処理のため「On Error Resume Next」が必要

	asUploadSyori = False
	
	
	'ファイル名取得
	xFolderNm   = apstrDateTime
	afFileDateNm = Left(xFolderNm,4) & Mid(xFolderNm,6,2) & Mid(xFolderNm,9,2) & Mid(xFolderNm,12,2) & Mid(xFolderNm,15,2) & Right(xFolderNm,2)
    
    xFolderNm = "aptxt"
	xFolderNm = xFolderNm & Right("00000000" & CStr(aplngLogonKigyoCd),8)
	xFolderNm = xFolderNm & Right("0000" & CStr(aplngLogonTempoCd),4) 
	xFolderNm = xFolderNm & afFileDateNm 
	xFolderNm = xFolderNm & apintTenpoKbn
	xFolderNm = xFolderNm & apstrComType

	'****************
	' ﾌｧｲﾙのｱｯﾌﾟﾛｰﾄﾞ
	'****************
	Set cFso  = Server.CreateObject("Scripting.FileSystemObject")
	xTempPath = Server.MapPath(LOAD_MAPPATH) & "\Tmpfile\" & afFolderNm & "\"
	
	'保存先フォルダ作成
	If cFso.FolderExists(xTempPath) = False Then
		cFso.CreateFolder(xTempPath)
	End If
    Set cFso = Nothing 
    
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
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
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
'*  関数名　　	: afGetUploadF 
'*  機能概要　	: [L_ｱｯﾌﾟﾛｰﾄﾞF_企業食材]より処理ｽﾃｰﾀｽを取得
'*  引数　　　	: 無し
'*  戻り値　　	: True:処理成功 False:処理失敗
'*  備考　　　	: 
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
'************************************************************************
	Dim xSql
	Dim xListCnt
	Dim xParameterList
    Dim xResultCode
	
	afGetUploadF = False
	
	Set xParameterList = New ParameterList
	
	'SQL文	
	xSql = ""
	xSql = xSql & "SELECT TOP 100 実行日時"
	xSql = xSql & "     , 企業CD"
	xSql = xSql & "     , 実行ﾕｰｻﾞID"
	xSql = xSql & "     , 処理ｽﾃｰﾀｽ"
	xSql = xSql & "     , 対象件数"
	xSql = xSql & "     , 処理件数"
	xSql = xSql & "     , ｴﾗｰ件数"
	xSql = xSql & "     , 処理対象ﾌｧｲﾙ名"
	xSql = xSql & "     , ﾊﾞｯｸｱｯﾌﾟﾌｧｲﾙ名"
	xSql = xSql & "     , IsNull(ｴﾗｰﾌｧｲﾙ名, '') AS ｴﾗｰﾌｧｲﾙ名"
	xSql = xSql & "     , 処理ID"
	xSql = xSql & "  FROM L_ｱｯﾌﾟﾛｰﾄﾞﾛｸﾞF_企業食材 "
	xSql = xSql & " WHERE 企業CD = ?"
	Call xParameterList.AddNumeric(Session("wk_ComCD"), 8, 0)
	xSql = xSql & " ORDER BY 実行日時 desc"

	'SQL実行
    xResultCode = cfSelectArrayData_CPT(xSql, xParameterList, xListCnt, xListTbl, "afGetUploadF(uploadhistory_ajax_search.asp):Action3", apstrLogName, apblnConst_DebugMode)
    Select Case xResultCode
    Case SQL_SUCCESS
	    '正常終了
	    afGetUploadF = True
    Case SQL_DATA_NONE
		apintDefault_ErrCd = SQL_DATA_NONE
    Case Else
        'SQL_NG
        If cfSystemRetryPossible(xResultCode) Then
            apintDefault_ErrCd = G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        Else
            apintDefault_ErrCd = SQL_NG
        End If
    End Select

    Set xParameterList = Nothing
	
End Function


Sub asAttacheAddHtml
'************************************************************************
'*	ファイル名	: Sub asAttacheAddHtml
'*	機能概要	: 添付資料
'*	備考		:
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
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
				<td class="cell_header2 cell_left" nowrap>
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
'*  更新履歴    : Rev 13.11.12 新規作成 by 原田
'*              : Rev 15.9.28  No.15_050 エラー検知、操作ログ取得 新API対応 by 田坂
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
				Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
					Response.Write(MSG_ERR001)
				Case Else
					Response.Write(MSG_ERR057)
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

