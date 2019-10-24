<!-- upload.asp -->
<%
'************************************************************************
'*	ファイル名　: upload.asp
'*  機能概要　　: アップロード画面を表示
'*  備考　　　　: 
'*  更新履歴　　: Rev 12.7.2 新規作成 by 神田
'************************************************************************
%>

<%
Sub asMakeHtml_Upload()
'************************************************************************
'*  関数名　　: Sub asMakeHtml_Upload()
'*  機能概要　: アップロードHTML作成処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.2 新規作成 by 神田
'************************************************************************
%>
<form enctype="multipart/form-data" id="frmUpLoad" name="frmUpLoad" action="../../common_t/upload.asp" method="post">
<table>
	<tr>
		<td nowrap class="cell_header cell_center" width="100px">送信ファイル</td>
		<td nowrap class="cell_field" width="300px">
			<input type="file" id="upLoadFile" name="uploadFile1" style="width:290px">
		</td>
	</tr>
	<tr>
		<td colspan="2" class="cell_right">
			<img src="<%= G_CON_IMG_BTN_SUB_TRANSMIT %>" id="btnUpload" class="img_button" alt="送信" style="margin-top:5px;">
			<img src="<%= G_CON_IMG_BTN_SUB_RESET %>" id="btnReset" class="img_button" alt="入力リセット" style="margin-top:5px;">
		</td>
	</tr>
</table>
<%	'セッションチェック用hidden項目
	Call csSessionCheck_hiddenHtml() %>
</form>
<%
End Sub
%>

<%
Function afGetMasterReceiveFilePath()
'************************************************************************
'*  関数名　　: Function afGetMasterReceiveFilePath()
'*  機能概要　: マスタ受信ファイルパス取得処理
'*  引数　　　: 無し
'*  戻り値　　: True:処理成功 / False:処理失敗
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.2 新規作成 by 神田
'************************************************************************
Dim xSql
Dim xFilePath

	afGetMasterReceiveFilePath = False

	xSql = "SELECT ISNULL(ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ,'') AS ﾏｽﾀ受信ﾌｧｲﾙﾊﾟｽ FROM M_ｺﾝﾄﾛｰﾙ WHERE ID = 1 "
	Select Case cfGetSearchData(xSql, xFilePath, False)
		Case SQL_NG
		'DBｴﾗｰ
			Call csOutputLogTxt(err.number, "afGetMasterReceiveFilePath(upload.asp):" & err.Description & "【SQL】" & xSql, "Error",Session("PROCID"))
			aplngErrorCd = P_CON_ERR_DB_ERROR
			Exit Function
		Case SQL_DATA_NONE
		'ﾃﾞｰﾀ無し
			aplngErrorCd = P_CON_ERR_NONE_CONTROL_MASTER
			Exit Function
	End Select

	If CStr(xFilePath) = "" Then
		'ファイルパスが無い
		aplngErrorCd = P_CON_ERR_NONE_CONTROL_MASTER
		Exit Function
	End If

	'SESSION情報に取得ファイルパスを設定
	Session("UploadFileSavePath") = xFilePath

	afGetMasterReceiveFilePath = True

End Function
%>

<%
Sub asDownLoadCSV()
'************************************************************************
'*  関数名　　: Sub asDownLoadCSV()
'*  機能概要　: CSVダウンロード処理
'*  引数　　　: 無し
'*  備考　　　: 
'*  更新履歴　: Rev 12.7.2 新規作成 by 神田
'************************************************************************

	'ﾀﾞｳﾝﾛｰﾄﾞ
	Response.Expires = 0
	Response.Buffer = True
	Response.Clear

	Response.AddHeader "Content-Disposition","filename=kintaiyotei.csv"
	Response.AddHeader "Content-Type", "text/csv; charset=iso-8859-1"
	Response.ContentType = "application/x-download"

	Response.Write "企業CD,店舗CD,年月日,社員H,PAH" 
	Response.Flush
	Response.End

End Sub
%>