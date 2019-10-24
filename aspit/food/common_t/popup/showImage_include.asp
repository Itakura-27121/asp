<!-- Rev 17.2.20  showImage_include.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : showImage_include.asp
'*  機能概要    : 汎用ファイルアップロードによりアップロードされた画像の画像表示の準備処理
'*  備考        : 使い方：
'*              :   このファイルは、<form>作成関数と画像表示呼び出しJavaScript関数で構成されています。
'*              :   以下のとおり使用してください。
'*              : 
'*              : １．INCLUDEに追加する
'*              :   テンプレートの場合、include_default.aspに以下を追加
'*              :   <!--#INCLUDE FILE="../../../food/common_t/popup/showImage_include.asp"-->
'*              : 
'*              : ２．<form>作成関数の呼び出し
'*              :   テンプレートの場合、kensaku_html.aspに以下を追加
'*              :   Call csCreateHtml_FormShowImage("frmShowImage", agstrLogName)
'*              : 
'*              : ３．JavaScript関数の定義
'*              :   テンプレートの場合、kensaku_js.aspに以下を追加
'*              :   Call csCreateJavascriptHtml_FunctionShowImage()
'*              : 
'*              : ４．アップロード画像表示処理
'*              :   ファイルID指定の場合…cfShowUploadedImageById("frmShowImage", vstrWorkCreateDate, vstrFileId)を呼び出す。
'*              :   参照用URL指定の場合…cfShowUploadedImageByReferUrl("frmShowImage", vstrFileName, vstrReferUrl)を呼び出す。
'*              : 
'*  更新履歴    : Rev 17.2.20  新規作成 by 吉村
'************************************************************************


Sub csCreateHtml_FormShowImage(ByVal vstrFormName, ByVal vstrLogName)
'************************************************************************
'*  関数名      : Sub csCreateHtml_FormShowImage()
'*  機能概要    : 画像表示用の<form>作成処理
'*  引数        : ByVal vstrFormName : フォーム名
'*              : ByVal vstrLogName  : ログ出力用名称
'*  備考        : 
'*  更新履歴    : Rev 17.2.20  新規作成 by 吉村
'************************************************************************
    If IsNull(vstrFormName) Or vstrFormName = "" Or IsNull(vstrLogName) Or vstrLogName = "" Then
        Err.Raise 5 '引数が不正です
    End If
%>
<form name="<% cwStr(vstrFormName) %>" action="../../../food/common_t/popup/showImage_popup.asp" target="<% cwStr(vstrFormName) %>Window" method="post">
    <%'セッションチェック用hidden項目%>
    <%Call csSessionCheck_hiddenHtml()%>
    <input type="hidden" name="strLogName" value="<% cwStr(vstrLogName) %>" />
    <input type="hidden" name="strWorkCreateDate" />
    <input type="hidden" name="strMethod" />
    <input type="hidden" name="strFileId" />
    <input type="hidden" name="strFileName" />
    <input type="hidden" name="strReferUrl" />
</form>
<%
End Sub


Sub csCreateJavascriptHtml_FunctionShowImage()
'************************************************************************
'*  関数名      : Sub csCreateJavascriptHtml_FunctionShowImage()
'*  機能概要    : 画像表示用のJavaScript関数定義HTML出力処理
'*  引数        : 無し
'*  備考        : 
'*  更新履歴    : Rev 17.2.20  新規作成 by 吉村
'************************************************************************
%>
<script type="text/javascript">
<!--
<%'
'************************************************************************
'*  JS関数名    : cfShowUploadedImageById
'*  機能概要    : アップロード画像表示処理（ファイルID指定）
'*  引数        : vstrFormName       : フォーム名
'*              : vstrWorkCreateDate : ワーク作成日時
'*              : vstrFileId         : ファイルID
'*  戻り値      : ポップアップウィンドウオブジェクト
'*  備考        : 
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************
%>
function cfShowUploadedImageById(vstrFormName, vstrWorkCreateDate, vstrFileId) {
    var xForm = document.getElementsByName(vstrFormName);
    if (!xForm && xForm.length != 1) {
        asConsoleLog("vstrFormNameが不正", "cfShowUploadedImageById");
        alert("指定された画像を表示できません");
        return;
    }
    if (!vstrWorkCreateDate) {
        asConsoleLog("vstrWorkCreateDateが未指定", "cfShowUploadedImageById");
        alert("指定された画像を表示できません");
        return;
    }
    if (!vstrFileId) {
        asConsoleLog("vstrFileIdが未指定", "cfShowUploadedImageById");
        alert("指定された画像を表示できません");
        return;
    }
    return cfShowUploadedImageByParameters({objForm:xForm[0], strWorkCreateDate:vstrWorkCreateDate, strMethod:"showImageById", strFileId:vstrFileId, strFileName:"", strReferUrl:""});
}

<%'
'************************************************************************
'*  JS関数名    : cfShowUploadedImageByReferUrl
'*  機能概要    : アップロード画像表示処理（参照用URL指定）
'*  引数        : vstrFormName : フォーム名
'*              : vstrFileName : ファイル名
'*              : vstrReferUrl : 参照用URL
'*  戻り値      : ポップアップウィンドウオブジェクト
'*  備考        : 
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************
%>
function cfShowUploadedImageByReferUrl(vstrFormName, vstrFileName, vstrReferUrl) {
    var xForm = document.getElementsByName(vstrFormName);
    if (!xForm && xForm.length != 1) {
        asConsoleLog("vstrFormNameが不正", "cfShowUploadedImageById");
        alert("指定された画像を表示できません");
        return;
    }
    if (!vstrFileName) {
        asConsoleLog("vstrFileNameが未指定", "cfShowUploadedImageById");
        alert("指定された画像を表示できません");
        return;
    }
    if (!vstrReferUrl) {
        asConsoleLog("vstrReferUrlが未指定", "cfShowUploadedImageById");
        alert("指定された画像を表示できません");
        return;
    }
    return cfShowUploadedImageByParameters({objForm:xForm[0], strWorkCreateDate:"", strMethod:"showImageByReferUrl", strFileId:"", strFileName:vstrFileName, strReferUrl:vstrReferUrl});
}

<%'
'************************************************************************
'*  JS関数名    : cfShowUploadedImageByParameters
'*  機能概要    : アップロード画像表示処理（内部用関数）
'*  引数        : vParameter : パラメータオブジェクト
'*  戻り値      : ポップアップウィンドウオブジェクト
'*  備考        : 
'*  更新履歴    : Rev 16.1.16 No.16_059 レシピPJ(調理工程表) 新規作成 by森川
'************************************************************************
%>
function cfShowUploadedImageByParameters(vParameter) {
    var xWindow = window.open("../../../food/common_t/vbs_null.asp", vParameter.objForm.target, "toolbar=no,menubar=no,location=no,scrollbars=yes,status=yes,resizable=yes");
    vParameter.objForm.strWorkCreateDate.value = vParameter.strWorkCreateDate;
    vParameter.objForm.strMethod.value = vParameter.strMethod;
    vParameter.objForm.strFileId.value = vParameter.strFileId;
    vParameter.objForm.strFileName.value = vParameter.strFileName;
    vParameter.objForm.strReferUrl.value = vParameter.strReferUrl;
    vParameter.objForm.submit();
    return xWindow;
}
// -->
</script>
<%
End Sub
%>
