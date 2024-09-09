<!-- kensaku_js.asp -->
<%
Response.Charset = "Shift_JIS"
'************************************************************************
'*  ファイル名  : pdf_js.asp
'*  機能概要    : 帳票出力用のJavaScript
'*  備考        : 他機能でのINCLUDE用
'*  更新履歴    : Rev 17.1.12  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 24.8.30  V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
%>

<script type="text/javascript">
<!--

<%'
'************************************************************************
'*  JS関数名    : asTCR120_Preview
'*  機能概要    : 帳票出力要求のJavaScript関数
'*  引数        : vParameterMap : 以下の要素を持つオブジェクト
'*              :   {procid             : プログラムID（"tmfk80" or "tcf080" or "tcf090"）
'*              :   ,strWorkCreateDate  : ワーク作成日時（"tmfk80"、または"tcf090"で使用）
'*              :   ,arrKouteihyoId     : 調理工程表IDの配列（"tcf080"の場合、これかarrKouteiHistIdのどちらかが必須）
'*              :   ,arrKouteiHistId    : 調理工程表履歴IDの配列（"tcf080"の場合、これかarrKouteihyoIdのどちらかが必須）
'*              :   ,blnLatestSnapshot  : 最新スナップショットフラグ（これがtrueの場合、arrKouteihyoIdが必須）
'*              :   ,blnIsTenpo         : 店舗用フラグ（"tmfk80"の場合のみ有効）
'*              :   }
'*  備考        : 呼び出し側画面では、以下の５つの関数の定義が必須
'*              : ・asShowMessage
'*              : ・afAjaxWaitShow
'*              : ・afAjaxWaitHide
'*              : ・asDebugShowMap
'*              : ・asConsoleLog
'*              : 画面ごとに以下の関数の定義が必須
'*              : tcf080：
'*              : ・asAdjustMaskLeft
'*              : 通常はテンプレートのdefault.jsに定義
'*  更新履歴    : Rev 17.1.12  No.16_059 レシピPJ(調理工程表) 新規作成 by 吉村
'*              : Rev 20.1.20  No.73 iOS12,iOS13,iPadOS,Android9対応のための改修（s-1031） by 川村
'*              : Rev 24.8.30  V2A9-1064 半製品生産入力、調理工程表からメニューレシピ設定への遷移画面の表示方法統一対応 (s-1337) by 白水
'************************************************************************
%>
function asTCR120_Preview(vParameter) {
    var P_CON_RESULT_CODE_RETRY = 100;<%'default_dim.aspのP_CON_RESULT_CODE_RETRYと同値'%>
    
    asConsoleLog(vParameter, "asTCR120_Preview");
    <%'パラメータ取得 '%>
    var xDataMap = {
         procid               : vParameter.procid
        ,strWorkCreateDate    : ""
        ,lngKouteihyoIdCount  : 0
        ,strKouteihyoId       : ""
        ,lngKouteiHistIdCount : 0
        ,strKouteiHistId      : ""
        ,blnLatestSnapshot    : (vParameter.blnLatestSnapshot ? 1 : 0)
        ,blnIsTenpo           : (vParameter.blnIsTenpo ? 1 : 0)
        ,lngRetryCount        : 0
        ,lngZeiHyojiKbn       : vParameter.lngZeiHyojiKbn
    };
    switch(vParameter.procid) {
    case "tmfk80":
        if (vParameter.strWorkCreateDate) {
            xDataMap["strWorkCreateDate"] = vParameter.strWorkCreateDate;
        } else {
            asConsoleLog("vParameter.strWorkCreateDateが未指定", "asTCR120_Preview");
            alert("<% cwStr(MSG_ERR027) %>");
            return;
        }
        break;
    case "tcf080":
        if (vParameter.blnLatestSnapshot && !vParameter.arrKouteihyoId) {
            asConsoleLog("blnLatestSnapshot=trueだが、arrKouteihyoIdが不正", "asTCR120_Preview");
            alert("<% cwStr(MSG_ERR027) %>");
            return;
        }
        if (vParameter.arrKouteihyoId && vParameter.arrKouteiHistId) {
            asConsoleLog("vParameter.arrKouteihyoIdとarrKouteihyoIdの両方が指定", "asTCR120_Preview");
            alert("<% cwStr(MSG_ERR027) %>");
            return;
        } else if (vParameter.arrKouteihyoId) {
            if (Array.isArray(vParameter.arrKouteihyoId) && vParameter.arrKouteihyoId.length > 0) {
                xDataMap["lngKouteihyoIdCount"] = vParameter.arrKouteihyoId.length;
                xDataMap["strKouteihyoId"] = vParameter.arrKouteihyoId[0];
            } else {
                asConsoleLog("vParameter.arrKouteihyoIdの設定が不正", "asTCR120_Preview");
                alert("<% cwStr(MSG_ERR027) %>");
                return;
            }
        } else if (vParameter.arrKouteiHistId) {
            if (Array.isArray(vParameter.arrKouteiHistId) && vParameter.arrKouteiHistId.length > 0) {
                xDataMap["lngKouteiHistIdCount"] = vParameter.arrKouteiHistId.length;
                xDataMap["strKouteiHistId"] = vParameter.arrKouteiHistId[0];
            } else {
                asConsoleLog("vParameter.arrKouteiHistIdの設定が不正", "asTCR120_Preview");
                alert("<% cwStr(MSG_ERR027) %>");
                return;
            }
        } else {
            asConsoleLog("vParameter.arrKouteihyoIdとarrKouteihyoIdの両方が未指定", "asTCR120_Preview");
            alert("<% cwStr(MSG_ERR027) %>");
            return;
        }
        break;
    case "tcf090":
        if (vParameter.strWorkCreateDate) {
            xDataMap["strWorkCreateDate"] = vParameter.strWorkCreateDate;
        } else {
            asConsoleLog("vParameter.strWorkCreateDateが未指定", "asTCR120_Preview");
            alert("<% cwStr(MSG_ERR027) %>");
            return;
        }
        break;
    default:
        asConsoleLog("vParameter.procidが不正", "asTCR120_Preview");
        alert("<% cwStr(MSG_ERR027) %>");
        return;
    }
    if (agblnDebugMode) {
        xDataMap["blnDebugMode"] = 1;
    }
    
    <%' ajaxWait画像を表示 '%>
    afAjaxWaitShow();
    <%' 帳票出力Ajax呼び出し（※調理工程表履歴IDの配列がある場合は再帰的に処理する） '%>
    var xFunc = function(vParameter, vDataMap, vIdx) {
        asDebugShowMap(vDataMap, "asTCR120_Preview");
        <%' Ajax実行 '%>
        csAspitAjaxJSON({
             name       : "asTCR120_Preview"
            ,url        : "../../tc/tcr120/pdfAjax.asp"
            ,data       : vDataMap
            ,procid     : vParameter.procid
            ,success    : function(json, textStatus, jqXHR) { // 正常系処理
                if (json.lngResultCode == <% cwStr(G_CON_RESULT_CODE_SUCCESSFUL) %>) {
                    if (json.strPdfName) {
                        <%' ajaxWait画面非表示化 '%>
                        afAjaxWaitHide();
                        <%' 帳票表示 '%>
                        var xUrl = "";
                        xUrl = xUrl + "../../tc/tcr120/pop_pdf.asp";
                        xUrl = xUrl + "?hidPdfFileName=" + json.strPdfName;
                        var xOption = ""
                        xOption = xOption + "width=900,height=700,left=50,top=50";
                        xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=yes";
                        window.open(xUrl, "", xOption);
                        if (json.strPdfName2) {
                            xUrl = "";
                            xUrl = xUrl + "../../tc/tcr120/pop_pdf.asp";
                            xUrl = xUrl + "?hidPdfFileName=" + json.strPdfName2;
                            xOption = ""
                            xOption = xOption + "width=900,height=700,left=100,top=100";
                            xOption = xOption + ",menubar=no,toolbar=no,location=no,status=no,resizable=yes,scrollbars=yes";
                            window.open(xUrl, "", xOption);
                        }
                    } else {
                        <%' 次の処理を実行 '%>
                        var xDataMap = vDataMap;
                        xDataMap["strWorkCreateDate"] = json.strWorkCreateDate;
                        if (vParameter.arrKouteihyoId && vParameter.arrKouteihyoId.length > 0) {
                            if (vIdx < vParameter.arrKouteihyoId.length) {
                                xDataMap["strKouteihyoId"] = vParameter.arrKouteihyoId[vIdx];
                            } else {
                                xDataMap["strKouteihyoId"] = "";
                            }
                        } else if (vParameter.arrKouteiHistId && vParameter.arrKouteiHistId.length > 0) {
                            if (vIdx < vParameter.arrKouteiHistId.length) {
                                xDataMap["strKouteiHistId"] = vParameter.arrKouteiHistId[vIdx];
                            } else {
                                xDataMap["strKouteiHistId"] = "";
                            }
                        } else {
                            asShowMessage(json.strResultMessage);
                            return;
                        }
                        xFunc(vParameter, xDataMap, vIdx + 1);
                    }
                } else if (json.lngResultCode == P_CON_RESULT_CODE_RETRY) {
                    <%' １秒後にリトライ '%>
                    var xDataMap = vDataMap;
                    xDataMap["strWorkCreateDate"] = json.strWorkCreateDate;
                    xDataMap["lngRetryCount"] = json.lngRetryCount;
                    xDataMap["strPdfType"] = json.strPdfType;
                    xDataMap["strKouteihyoId"] = "";
                    xDataMap["strKouteiHistId"] = "";
                    setTimeout(function() {
                        xFunc(vParameter, xDataMap, vIdx);
                    }, 1000);
                } else {
                    <%' エラー '%>
                    asShowMessage(json.strResultMessage);
                    <%' ajaxWait画面非表示化 '%>
                    afAjaxWaitHide();
                    <%' 画面ごとのエラー時処理 '%>
                    switch(vParameter.procid) {
                        case "tcf080":
                            <%'明細固定列の位置調整'%>
                            asAdjustMaskLeft();
                            break;
                        default:
                            break;
                    }
                }
            }
            ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
                <%' ajaxエラー '%>
                asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                <%' ajaxWait画面非表示化 '%>
                afAjaxWaitHide();
            }
        });
    };
    xFunc(vParameter, xDataMap, 1);
}

// -->
</script>
