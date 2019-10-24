<!-- BankBranchSelect_js.asp -->
<%
'************************************************************************
'*  ファイル名  : BankBranchSelect_js.asp
'*  機能概要    : 銀行支店セレクトボックス用Javascript関数定義
'*  備考        : 
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************

'************************************************************************
'*  関数名      : Sub csIncludeJavaScript_BankBranchSelect()
'*  機能概要    : 銀行支店セレクトボックス用のJavascript関数定義
'*  引数        : 無し
'*  備考        : 呼び出し方はdescription.aspを参照。
'*              : 
'*              : ★★★ パラメータについて ★★★
'*              : Javascript関数「cfInitializeBankBranchSelect」の引数の説明コメントを参照
'*              : 
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
Sub csIncludeJavaScript_BankBranchSelect()
    
    Call csIncludeCommon_Param()
%>
<script type="text/javascript">
<!--

<%' HTMLのロード後処理 '%>
$(function(){
    <%' セレクトボックス・検索レイヤ用のJavaScript変数初期化 '%>
    cfInitialze_Select_Common();
});

<%
'************************************************************************
'*  JS関数名    : cfInitializeBankBranchSelect
'*  機能概要    : セレクトボックス用オブジェクトの初期化処理
'*  引数        : vParameterMap : 以下の要素を持つオブジェクト
'*              :   {strSelectId          : セレクトボックスのID（※指定のIDが見つからない場合nullが返却される）
'*              :   ,strInitValue         : 初期選択値
'*              :   ,lngFlagNoSelect      : 選択無し表示フラグ(0:表示しない、1:表示する、2:連動の直近の親(銀行)が選択無しの場合選択無しのみ)
'*              :   ,lngNoSelectLabelType : 選択無し項目のラベル区分
'*              :   ,lngValueType         : 値の持ち方（0:銀行支店CD、その他:エラー）
'*              :   ,lngFlagKeepSelected  : 連動時値保持フラグ(0:保持しない、1:保持する)
'*              :   ,objBankSelect        : 連動させる銀行セレクトボックス用オブジェクト(省略時連動無し)
'*              :   ,blnDebugMode         : デバッグモードフラグ
'*              :   }
'*  戻り値      : セレクトボックス用オブジェクト
'*              : 「.load()」を呼び出すことで、初期化できる。
'*  備考        : ★★★ セレクトボックスの中身について ★★★
'*              : ・lngValueType＝0(G_CON_BANK_BRANCH_SELECT_VALUE_TYPE_CODE)
'*              :   Value : 銀行支店CD
'*              :   Text  : 支店名
'*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
%>
function cfInitializeBankBranchSelect(vParam) {
    if (!vParam) {
        alert("パラメータが未指定です。");
        return null;
    }
    <%' xSelectObj初期化 '%>
    var xSelectObj = [];
    xSelectObj.strSelectId          = vParam.strSelectId;
    xSelectObj.strInitValue         = vParam.strInitValue;
    xSelectObj.lngFlagNoSelect      = vParam.lngFlagNoSelect - 0;
    xSelectObj.lngNoSelectLabelType = vParam.lngNoSelectLabelType - 0;
    xSelectObj.lngValueType         = vParam.lngValueType - 0;
    xSelectObj.lngFlagKeepSelected  = vParam.lngFlagKeepSelected - 0;
    xSelectObj.lngValueType         = vParam.lngValueType - 0;
    xSelectObj.objBankSelect        = vParam.objBankSelect;
    xSelectObj.blnDebugMode         = vParam.blnDebugMode;
    xSelectObj.$selectbox       = $("#" + xSelectObj.strSelectId);
    xSelectObj.strSetValue      = xSelectObj.strInitValue;
    xSelectObj.strNoSelectValue = "0";
    xSelectObj.blnIsValueUnique = false;
    xSelectObj.blnInitFlag      = true;
    xSelectObj.blnDisabledFlag  = false;
    xSelectObj.blnLoadFlag      = false;
    if (xSelectObj.$selectbox.size() == 0) {
        if (xSelectObj.blnDebugMode) {
            alert("デバッグモード警告：セレクトボックスが見つかりません＝[" + xSelectObj.strSelectId + "]");
        }
        return null;
    }
    if (!cfIsSelectBox(xSelectObj.strSelectId)) {
        if (xSelectObj.blnDebugMode) {
            alert("デバッグモード警告：セレクトボックスではありません＝[" + xSelectObj.strSelectId + "]");
        }
        return null;
    }
    switch (xSelectObj.lngValueType) {
    case <% = G_CON_BANK_BRANCH_SELECT_VALUE_TYPE_CODE %>:
        xSelectObj.blnIsValueUnique = false;
        break;
    default:
        if (xSelectObj.blnDebugMode) {
            alert("デバッグモード警告：lngValueTypeが不正です＝[" + xSelectObj.lngValueType + "]");
        }
        return null;
    }
    <%
    '************************************************************************
    '*  JS関数名    : xSelectObj.load
    '*  機能概要    : セレクトボックスの内容初期化処理
    '*  引数        : 無し
    '*  備考        : 
    '*  更新履歴    : Rev 17.3.24  案件No.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
    '************************************************************************
    %>
    xSelectObj.load = function() {
        <%' ロード中の場合処理を抜ける '%>
        if (xSelectObj.blnLoadFlag) {
            return;
        }
        xSelectObj.blnLoadFlag = true;
        <%' セレクトボックス無効化 '%>
        xSelectObj.blnDisabledFlag = xSelectObj.$selectbox.prop("disabled");
        xSelectObj.$selectbox.prop("disabled", true);
        <%' 選択銀行CD取得（銀行セレクト(シングルセレクト)が存在する場合） %>
        var xSelBankCd = "0";
        if (xSelectObj.objBankSelect && cfIsSingleSelectBox(xSelectObj.objBankSelect.strSelectId)) {
            xSelBankCd = xSelectObj.objBankSelect.$selectbox.val();
        }
        <%' Ajaxパラメータ '%>
        var xDataMap = {
             strSelectId            : xSelectObj.strSelectId
            ,lngFlgNoSelect         : xSelectObj.lngFlagNoSelect
            ,lngNoSelectLabelType   : xSelectObj.lngNoSelectLabelType
            ,lngValueType           : xSelectObj.lngValueType
            ,lngSelBankCd           : xSelBankCd
            ,blnDebugMode           : xSelectObj.blnDebugMode
            ,intDefaultDBConnection : "<% = agintDefaultDBConnection %>"
        };
        <%' セレクトボックス用のAjaxLoad実行 '%>
        csLoadForSelectbox(xSelectObj, "../../common_t/selectbox_param/bank_branch/BankBranchSelect_ajax.asp", xDataMap, "<% cwStr(SESSION("PROCID")) %>");
    }
    
    <%
    ' リセット時の設定
    ' ・親セレクトボックス(シングルセレクト)が存在する場合 ⇒ 初期表示フラグだけを立てる
    ' ・上記以外                                           ⇒ 初期表示フラグを立ててセレクトボックス初期化
    %>
    if (agSelect_Common_FormId != "") {
        $(document).on("reset", "#" + agSelect_Common_FormId, function(){
            xSelectObj.strSetValue = xSelectObj.strInitValue;
            xSelectObj.blnInitFlag = true;
            if (xSelectObj.objBankSelect && cfIsSingleSelectBox(xSelectObj.objBankSelect.strSelectId)) {
                //load無し
            } else {
                xSelectObj.load();
            }
        });
    }
    <%
    ' 親セレクトボックスとの連動を設定
    ' ・銀行セレクト(シングルセレクト)が存在する場合 ⇒ 銀行セレクトに連動してセレクトボックス初期化
    ' ・上記以外                                     ⇒ 初期ロードでセレクトボックス初期化
    %>
    if (xSelectObj.objBankSelect && cfIsSingleSelectBox(xSelectObj.objBankSelect.strSelectId)) {
        xSelectObj.objBankSelect.$selectbox.change(function(){
            if (xSelectObj.lngFlagKeepSelected == 1 && xSelectObj.blnInitFlag) {
                var xTempVal = xSelectObj.$selectbox.val();
                if (xSelectObj.$selectbox.prop("multiple") && $.isArray(xTempVal)) {
                    xTempVal = xTempVal.join();
                }
                xSelectObj.strSetValue = xTempVal;
                xSelectObj.blnInitFlag = true;
            }
            xSelectObj.load();
        });
    } else {
        <%' 初期ロードでセレクトボックス初期化 '%>
        xSelectObj.load();
    }
    return xSelectObj;
}
//-->
</script>
<%
End Sub
%>
