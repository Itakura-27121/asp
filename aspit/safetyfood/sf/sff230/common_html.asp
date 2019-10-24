<!-- Rev12.11.6 common_html.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateHtml_Common_AjaxWait()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Common_AjaxWait() 
'*  機能概要	: Ajax処理待ち画像のHTMLを生成する
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev12.11.6 新規作成 by 神田
'************************************************************************
%>
<div id="idAjaxResultBlock" style="display:none">
</div>
<img id="imgAjaxWait" src="<%= G_CON_IMG_ICON_AJAX_WAIT%>">
<div id="idAjaxWaitBlock">&nbsp;</div>
<iframe src="../../../food/common_t/vbs_null.asp" id="idAjaxWaitBlockIFrame"></iframe>

<div id="idAjaxWaitBlock_ForUpload">&nbsp;</div>
<iframe src="../../../food/common_t/vbs_null.asp" id="idAjaxWaitBlockIFrame_ForUpload"></iframe>
<%	
End Sub
%>

<%
Sub asCreateHtml_Common_Message()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Common_Message() 
'*  機能概要	: メッセージ表示用のHTMLを生成する
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev12.11.6 新規作成 by 神田
'************************************************************************
%>
<div id="idJyokenMessageBlock" style="display:none; margin-top:20px; margin-bottom:20px;">
	<div class="forMessage" id="spanJyokenMessage" style="width:900px; text-align:center;"></div>
</div>
<%	
End Sub
%>

<%
Sub asCreateHtml_Common_SpaceForIPad()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Common_SpaceForIPad() 
'*  機能概要	: iPad用のスペースHTMLを生成する(横幅を自動縮小させるため)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev12.11.6 新規作成 by 神田
'************************************************************************
	If cfEqDeviceType(G_CON_DEVICE_IPAD) Then%>
	<div id="idSpaceForIPad" style="display:block;"></div>
<%	End If
End Sub
%>

<%
Sub asCreateHtml_Common_ExcelDownload()
'************************************************************************
'*  関数名		: Sub asCreateHtml_Common_ExcelDownload() 
'*  機能概要	: iPad用のスペースHTMLを生成する(横幅を自動縮小させるため)
'*  引数		: 無し
'*  備考		:
'*  更新履歴	: Rev12.11.6 新規作成 by 神田
'************************************************************************
%>
	<form name="frmExcelDownload" method="post" onsubmit="return false;" target="ifraExcelDownload" action="../sff230/file_download.asp">
		<input type="hidden" name="hidExcelDownloadFlag" value="1">
	</form>
	<iframe style="display:none;" name="ifraExcelDownload"></iframe>
<%
End Sub
%>