<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../defaultConnection.asp"-->
<!--#INCLUDE FILE="../tsf280/default_const.asp"-->
<!--#INCLUDE FILE="../tsf280/default_dim.asp"-->
<%
'************************************************************************
'*  ファイル名  : upload_layeriframe_Form.asp
'*  機能概要    : アップロード処理のファイルアップロードフォーム画面の処理
'*  備考        : (レイヤ内インラインフレーム)
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
	'■変数宣言
	'なし
	
	'POSTされた値を取得
	agstrLogName     = cfRequestToCStr("strLogName")
	apblnUploadMessageFlg = (cfRequestToCStr("blnMessageFlg") = "True")

	'--------------------------------------------------------
	' セッションチェック
	'--------------------------------------------------------
    If Not cfValidateSessionConnection() Then
        Err.Raise 9999, , "Session Timeout"
    End If
	
'インラインフレーム内HTMLを作成
Response.Clear()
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
%>
<link rel="StyleSheet" type="text/css" href="<%= TS_CSS %>">
<link rel="StyleSheet" type="text/css" href="../tsf280/default.css?20160404a">
<title><%= P_CON_TITLE_BROWSER%></title>
</head>
<body>

<%' ファイルアップロードなので"multipart/form-data" %>
<form enctype="multipart/form-data" name="frmUpload" action="upload_layeriframe_Start.asp" method="post">
	<table width="90%" align="center">
	<tr>
		<td >
        <% If apblnUploadMessageFlg Then %>
        パターン設定がされていません。標準パターンでアップロードを行います。
        <label for="chkShowMessage">
        <input type="checkbox" id="chkShowMessage" name="chkShowMessage" value="1"/>次回以降非表示
        </label>
        <% End If %>
			<table width="100%" align="center">
			<tr>
				<td class="cell_header cell_center" width="120px">送信ファイル</td>
				<td class="cell_field cell_left">
					<input type="file" name="uploadFile1" id="uploadFile1" style="width:340px; background-color:white;" onKeyPress="return false;">
				</td>
			</tr>
			</table>
		</td>
	</tr>
	<tr>
		<td>
			<table align="right">
				<tr>
                    <td width="300px;" >
                        <label for="chkSendMail" id="lblSendMail">
                        <input type="checkbox" id="chkSendMail" name="chkSendMail" value="1"/>アップロード結果のメール送信を行う
                        </label>
                    </td>
					<td style="height:35px; text-align:right; vertical-align:bottom;">
						<img src="<%= G_CON_IMG_BTN_SUB_TRANSMIT %>" name="imgUpload" class="img_button" alt="送信" title="送信">
					</td>
					<td width="20px;">&nbsp;</td>
					<td style="height:35px; text-align:right; vertical-align:bottom;">
						<img src="<%= G_CON_IMG_BTN_SUB_RESET %>" name="imgReset" class="img_button" alt="入力リセット" title="入力リセット">
					</td>
				</tr>
			</table>
		</td>
	</tr>
	</table>
</form>
<%
' 共通Javascript読み込み
Call csIncludeCommonJavaScriptHtml()
%>
<script type="text/javascript">

    var apKensakuParameter;

    $(function(){

        apKensakuParameter = cfCreateParameterObj("frmUpload");
        <%'クッキー値の適用 '%>
        $("input[name='chkSendMail'][value='" + csLoadCookie("chkSendMail", "1") +"']").prop("checked", true);
        $(document).on("click", "img.img_button", function() {
		
            // 全画像ボタンをdisabled化
            $(".img_button").prop("disabled", true);
		
            // name属性からどの画像ボタンが押下されたかを判断
            var xName = $(this).attr("name");
            switch (xName) {
            case "imgUpload":	// 『送信』（ボタン）
                asUploadStart();
                break;
            case "imgReset":    // 『リセット』（ボタン）
                frmUpload.reset();
                $("input[name='chkSendMail'][value='" + csLoadCookie("chkSendMail", "1") +"']").prop("checked", true);
                break;
            }

            // 全画像ボタンのDisabled解除
            $(".img_button").prop("disabled", false);
        })
    })
<!--
<%
'************************************************************************
'*  JS関数名    : asUploadStart
'*  機能概要    : 添付ファイルのチェックとアップロード処理の開始
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 16.4.4 新規作成 by 末永
'************************************************************************
%>
function asUploadStart() {
    $("img.img_button").hide();
    $("#lblSendMail").hide();
	$("#uploadFile1").prop("disabled", true);
	if ($("#uploadFile1").val() == "") {
		alert("ファイルを選択してください");
		$("img.img_button").show();
		$("#lblSendMail").show();
		$("#uploadFile1").prop("disabled", false);
		return;
	}
	$("#uploadFile1").prop("disabled", false);

	<%'クッキー値保存 '%>
    csSaveCookie("chkSendMail", cfNullToDefault($("input[name=chkSendMail]:checked").val(),"0"));
	
	frmUpload.submit();
}
// -->
</script>
</body>
</html>
