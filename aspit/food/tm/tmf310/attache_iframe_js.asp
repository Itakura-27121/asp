<!-- attache_iframe_js.asp -->
<%
Response.Charset = "Shift_JIS"
%>

<%
Sub asCreateJavascriptHtml_AttacheIframe()
'************************************************************************
'*  関数名      : Sub asCreateJavascriptHtml_Meisai() 
'*  機能概要    : 明細検索・表示画面のJavascriptを出力する
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
<script type="text/javascript">
<!--

<%
'************************************************************************
'*	JS関数名    : asChkTemp
'*	機能概要    : 添付ファイルチェック処理
'*	引数        : 無し
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asChkTemp(){

	asAttacheBtnDisplayChange(0);
	var apFile = document.getElementById("uploadFile1").value;
    
	if(apFile ==''){
		alert("ファイルを選択してください");
		asAttacheBtnDisplayChange(1);
		return false;
	}
	document.getElementById("uploadFile1").disabled = false;
	document.frmAttache.submit();
	//asUploadHistory(2);

	return true;
}	


function asSyohinInfoDownload() {
	//alert("商品情報ダウンロード処理");
	asAttacheBtnDisplayChange(0);
	document.frmDownloadSyohinInfo.submit();
}

<%
'************************************************************************
'*	JS関数名    : asAttacheLayer_DownloadFile
'*	機能概要    : 添付ファイルをダウンロードする
'*	引数        : xShoriID   : 処理ID
'*	            : xFileKubun : ファイル区分(1:バックアップファイル、2:エラーファイル)
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asAttacheLayer_DownloadFile() {
	document.frmAttacheLayer_FileDownload.submit();
}
<%
'************************************************************************
'*	JS関数名    : asAttacheLayer_FileDelete
'*	機能概要    : 添付ファイルを削除する
'*	引数        : 
'*	備考        : 無し
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'************************************************************************
%>
function asAttacheLayer_FileDelete() {
	asAttacheBtnDisplayChange(0);
	document.frmAttacheLayer_FileDelete.submit();
}

<%
'************************************************************************
'*	JS関数名    : asAttacheBtnDisplayChange
'*	機能概要    : 画像ボタン表示制御
'*	引数        : xPhase 0:全非表示 1:全表示
'*	備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'***************************************************f*********************
%>
function asAttacheBtnDisplayChange(xPhase){
	switch(xPhase){
		case 0:
		//全非表示
			if(document.getElementById("btnAttacheDownloadData") != null){
				document.getElementById("btnAttacheDownloadData").style.display = 'none';
			}
			//if(document.getElementById("btnSyohinInfoDownloadData") != null){
			//	document.getElementById("btnSyohinInfoDownloadData").style.display = 'none';
			//}
			if(document.getElementById("btnAttacheUploadData") != null){
				document.getElementById("btnAttacheUploadData").style.display = 'none';
			}
			if(document.getElementById("btnAttacheDelete") != null){
				document.getElementById("btnAttacheDelete").style.display = 'none';
			}
			if(document.getElementById("uploadFile1") != null){
				document.getElementById("uploadFile1").disabled = true;
			}
			break;
		case 1:
		//全表示
			if(document.getElementById("btnAttacheUploadData") != null){
				document.getElementById("btnAttacheUploadData").style.display = 'block';
			}
			//if(document.getElementById("btnSyohinInfoDownloadData") != null){
			//	document.getElementById("btnSyohinInfoDownloadData").style.display = 'block';
			//}
			if(document.getElementById("btnAttacheDownloadData") != null){
				document.getElementById("btnAttacheDownloadData").style.display = 'block';
			}
			if(document.getElementById("btnAttacheDelete") != null){
				document.getElementById("btnAttacheDelete").style.display = 'block';
			}
			if(document.getElementById("uploadFile1") != null){
				document.getElementById("uploadFile1").disabled = false;
			}
			break;
	}
}	

<%
'************************************************************************
'*	JS関数名    : submitStop
'*	機能概要    : Enter、Backspaceによるsubmit制御
'*	引数        : 
'*	備考        : 
'*  更新履歴    : Rev 13.5.30 新規作成 by tamura
'***************************************************f*********************
%>
function submitStop(e){
	//event.keyCode = 0;
	return false;
}
// -->
</script>
<%end sub%>