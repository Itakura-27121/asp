<!-- common_js.asp -->
<%
'************************************************************************
'*  モジュール名    : common_js.asp
'*  機能概要        : セレクトボックス共通Javascript処理（パラメータクエリ対応版）
'*  備考            : 
'*  更新履歴        : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*                  : Rev 13.9.25  仕入先ログイン用追加 by 吉村
'*                  : Rev 15.3.17  対象外店舗の選択状態まで変わってしまうバグの修正 by 吉村
'*                  : Rev 16.12.8  マルチセレクトであってもchangeイベントを発生させるように修正 by 吉村
'************************************************************************
Dim agbln_SelectboxParam_IncludedFlg
	agbln_SelectboxParam_IncludedFlg = True


Sub csIncludeCommon_Param()
'************************************************************************
'*  関数名      : Sub csIncludeCommon_Param()
'*  機能概要    : セレクトボックス共通のHTMLヘッダ内インクルード文を作成
'*  引数        : 無し
'*  備考        : ２回以上呼ばれても１回しか出力しない
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 13.9.25  仕入先ログイン用追加 by 吉村
'************************************************************************
	If Not(agbln_SelectboxParam_IncludedFlg) Then
		Exit Sub
	End If
%>
<script type="text/javascript">
<!--

var agSelect_Common_Init_Flag			= true;			<%' 変数初期化フラグ '%>
var agSelect_Common_Mode				= "0";			<%' モード(0:通常 1:ｼﾞｰ本部 2:ｻﾞｰ本部 3:SVR) '%>
var agSelect_Common_MstReferType		= "1";			<%' マスタ参照区分（1:マスタ系用、2:実績系用） '%>
var agSelect_Common_FlagMaintenanceOnly	= "0";			<%' メンテナンス企業限定フラグ（0:限定なし、1:メンテナンス可能企業のみ） '%>
var agSelect_Common_LogonKigyoCd		= "";			<%' ログオン企業CD '%>
var agSelect_Common_LogonUserId			= "";			<%' ログオンユーザID '%>
var agSelect_Common_LogonShiiresakiCd	= "";			<%' ログオン仕入先CD '%>
var agSelect_Common_LogonEigyoshoCd		= "";			<%' ログオン営業所CD '%>
var agSelect_Common_KitenDay			= "0000/00/00";	<%' 基点日 ※閉店店舗も表示する場合は"0000/00/00"をセット '%>
var agSelect_Common_TenpoKubun			= "1";			<%' 表示店舗区分(0:店舗、1:店舗+本部、2:店舗+配送、3:本部+配送、4:配送、9:全て) '%>
var agSelect_Common_FormId				= "";			<%' 所属フォーム名 '%>

var agSelect_Common_Func_AjaxWaitShow;		<%' 待ち画像表示関数 '%>
var agSelect_Common_Func_AjaxWaitHide;		<%' 待ち画像非表示関数 '%>
var agSelect_Common_Func_EscapeSJIS;		<%' 文字列エスケープ関数 '%>

<%
'************************************************************************
'*  JS関数名    : cfInitialze_Select_Common
'*  機能概要    : 変数の初期化処理
'*  引数        : 無し
'*  備考        : ２回以上呼ばれても１回しか実行しない
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 13.9.25  仕入先ログイン用追加 by 吉村
'************************************************************************
%>
function cfInitialze_Select_Common() {
	if (agSelect_Common_Init_Flag) {
		if ($("#idSelect_Common_Mode").size()					!= 0) {agSelect_Common_Mode					= $("#idSelect_Common_Mode").val();}
		if ($("#idSelect_Common_MstReferType").size()			!= 0) {agSelect_Common_MstReferType			= $("#idSelect_Common_MstReferType").val();}
		if ($("#idSelect_Common_FlagMaintenanceOnly").size()	!= 0) {agSelect_Common_FlagMaintenanceOnly	= $("#idSelect_Common_FlagMaintenanceOnly").val();}
		if ($("#idSelect_Common_LogonKigyoCd").size()			!= 0) {agSelect_Common_LogonKigyoCd			= $("#idSelect_Common_LogonKigyoCd").val();}
		if ($("#idSelect_Common_LogonUserId").size()			!= 0) {agSelect_Common_LogonUserId			= $("#idSelect_Common_LogonUserId").val();}
		if ($("#idSelect_Common_LogonShiiresakiCd").size()		!= 0) {agSelect_Common_LogonShiiresakiCd	= $("#idSelect_Common_LogonShiiresakiCd").val();}
		if ($("#idSelect_Common_LogonEigyoshoCd").size()		!= 0) {agSelect_Common_LogonEigyoshoCd		= $("#idSelect_Common_LogonEigyoshoCd").val();}
		if ($("#idSelect_Common_KitenDay").size()				!= 0) {agSelect_Common_KitenDay				= $("#idSelect_Common_KitenDay").val();}
		if ($("#idSelect_Common_TenpoKubun").size()				!= 0) {agSelect_Common_TenpoKubun			= $("#idSelect_Common_TenpoKubun").val();}
		if ($("#idSelect_Common_FormId").size()					!= 0) {agSelect_Common_FormId				= $("#idSelect_Common_FormId").val();}
		agSelect_Common_Init_Flag = false;
	}
}

<%'
'************************************************************************
'*  JS関数名    : cfInitialze_Select_Common_Func
'*  機能概要    : 関数変数の初期化処理
'*  引数        : 無し
'*  備考        : 定義済みはスキップ
'*  更新履歴    : Rev 13.6.3   No.13_002 アイビー向け開発 新規作成 by 吉村
'************************************************************************
%>
function cfInitialze_Select_Common_Func() {
	if (agSelect_Common_Func_AjaxWaitShow == undefined) {
		if ($("#idSelect_Common_Func_AjaxWaitShow").size() != 0) {
			agSelect_Common_Func_AjaxWaitShow = eval($("#idSelect_Common_Func_AjaxWaitShow").val());
		} else {
			agSelect_Common_Func_AjaxWaitShow = eval("afAjaxWaitShow");
		}
	}
	if (agSelect_Common_Func_AjaxWaitHide == undefined) {
		if ($("#idSelect_Common_Func_AjaxWaitHide").size() != 0) {
			agSelect_Common_Func_AjaxWaitHide = eval($("#idSelect_Common_Func_AjaxWaitHide").val());
		} else {
			agSelect_Common_Func_AjaxWaitHide = eval("afAjaxWaitHide");
		}
	}
	if (agSelect_Common_Func_EscapeSJIS == undefined) {
		if ($("#idSelect_Common_Func_EscapeSJIS").size() != 0) {
			agSelect_Common_Func_EscapeSJIS = eval($("#idSelect_Common_Func_EscapeSJIS").val());
		} else {
			agSelect_Common_Func_EscapeSJIS = eval("afAjaxSearch_EscapeSJIS");
		}
	}
}

<%'
'************************************************************************
'*  JS関数名    : csLoadForSelectbox
'*  機能概要    : セレクトボックス用のAjaxLoad実行
'*  引数        : vSelectObj : セレクトボックス用オブジェクト。以下の要素を持っていなければならない。
'*              :   {strSelectId          : セレクトボックスのID
'*              :   ,$selectbox           : セレクトボックスのjQueryオブジェクト
'*              :   ,blnIsValueUnique     : 値が一意か否か
'*              :   ,blnInitFlag          : 初期処理フラグ（true時はstrSetValueを適用する、false時は先頭項目を選択）
'*              :   ,strSetValue          : 設定用の値
'*              :   ,strNoSelectValue     : 選択なしとして扱う値（例："0"）
'*              :   ,blnDisabledFlag      : 編集不可情報引継ぎフラグ
'*              :   ,blnLoadFlag          : ロード中フラグ
'*              :   ,blnDebugMode         : デバッグモードフラグ
'*              :   }
'*              : vUrl       : リクエストを送信する先のURL
'*              : vDataMap   : サーバに送信する値
'*              : vPROCID    : SESSION("PROCID")の値
'*  備考        : 後述の「csFunctionLoadSelectCallBack_Param_Special」のJavaScript関数化版
'*  更新履歴    : Rev 17.3.24  案件NoNo.16_074による銀行・銀行支店セレクト追加対応・新規追加 by 吉村
'************************************************************************
%>
function csLoadForSelectbox(vSelectObj, vUrl, vDataMap, vPROCID) {
    <%' 一度中を空にする '%>
    vSelectObj.$selectbox.html("");
    <%' Ajax実行 '%>
    csAspitLoad({
         selector   : "#" + vSelectObj.strSelectId
        ,name       : "csLoadForSelectbox"
        ,url        : vUrl
        ,data       : vDataMap
        ,procid     : vPROCID
        ,success    : function(responseText, textStatus, jqXHR) {
            if (vSelectObj.blnInitFlag) {
                try {
                    var xArray;
                    if (vSelectObj.$selectbox.prop("multiple")) {
                        xArray = vSelectObj.strSetValue.split(/,\ |,/);
                    } else {
                        vSelectObj.$selectbox.val(vSelectObj.strSetValue);
                        xArray = new Array(vSelectObj.strSetValue);
                    }
                    var xNoSelect = true;
                    for (xKey in xArray) {
                        if (xArray[xKey] == vSelectObj.strNoSelectValue) {
                            xNoSelect = true;
                            break;
                        }
                        if (xArray[xKey].length > 0) {
                            if (vSelectObj.blnIsValueUnique) {
                                if (xArray[xKey] == "0") {
                                    $("#idOption0_" + vSelectObj.strSelectId).prop("selected", true);
                                } else {
                                    $("#idOption_" + vSelectObj.strSelectId + "_" + xArray[xKey]).prop("selected", true);
                                }
                            } else {
                                vSelectObj.$selectbox.find("option[value='" + xArray[xKey] + "']").prop("selected", true);
                            }
                            xNoSelect = false;
                        }
                    }
                    if (!xNoSelect && $("#" + vSelectObj.strSelectId + " > option:selected").length == 0) {
                        xNoSelect = true;
                    }
                    if (xNoSelect) {
                        vSelectObj.$selectbox.find("option").prop("selected", false);
                        $("#" + vSelectObj.strSelectId + " > option:first").prop("selected", true);
                    }
                    vSelectObj.$selectbox.get(0).scrollTop = 0;
                } catch (e) {
                    if (vSelectObj.blnDebugMode) {
                        try {
                            alert("InitializeError : name=" + e.name + " : message=" + e.message + " : number=" + e.number + " : description=" + e.description);
                        } catch (e) {
                        }
                    }
                }
            } else {
                $("#" + vSelectObj.strSelectId + " > option:first").prop("selected", true);
            }
            <%' セレクトボックス無効化解除 '%>
            if (!vSelectObj.blnDisabledFlag) {
                vSelectObj.$selectbox.prop("disabled", false);
            }
            <%' セレクトボックス変更イベントの起動 '%>
            vSelectObj.$selectbox.trigger("change");
            
            <%' 初期表示フラグを解除 '%>
            vSelectObj.blnInitFlag = false;
        }
        ,complete   : function(responseText, textStatus, jqXHR) {
            vSelectObj.blnLoadFlag = false;
        }
    });
}
<%'
'************************************************************************
'*  JS関数名    : cfOnChangeCheckBox_SearchMultiSelect
'*  機能概要    : チェックボックス押下時処理
'*  引数        : $vSelect     : セレクトボックスのjQueryオブジェクト
'*              : $vOption0    : セレクトボックスの選択無しのjQueryオブジェクト
'*              : vFlg         : チェックされた場合true, チェック解除された場合false
'*              : vValue       : チェックボックスのvalue値
'*  備考        : 
'*  更新履歴    : Rev 15.3.17  新規作成 by 吉村
'*              : Rev 16.12.8  マルチセレクトであってもchangeイベントを発生させるように修正 by 吉村
'************************************************************************
%>
function cfOnChangeCheckBox_SearchMultiSelect($vSelect, $vOption0, vFlg, vValue) {
    if (vFlg) {
        $vSelect.find("option[value='" + vValue + "']").prop("selected", true);
        $vOption0.prop("selected", false);
    } else {
        $vSelect.find("option[value='" + vValue + "']").prop("selected", false);
        if ($vSelect.val() == null) {
            $vOption0.prop("selected", true);
        }
    }
    $vSelect.trigger("change");
}
<%'
'************************************************************************
'*  JS関数名    : cfChangeAllCheckbox_SearchMultiSelect
'*  機能概要    : チェックボックスの全変更処理
'*  引数        : $vSelect     : セレクトボックスのjQueryオブジェクト
'*              : $vOption0    : セレクトボックスの選択無しのjQueryオブジェクト
'*              : vFlg         : チェックされた場合true, チェック解除された場合false
'*              : $vCheckBoxes : レイヤ上表示中チェックボックスのjQueryオブジェクト
'*  備考        : 
'*  更新履歴    : Rev 15.3.17  新規作成 by 吉村
'************************************************************************
%>
function cfChangeAllCheckbox_SearchMultiSelect($vSelect, $vOption0, vFlg, $vCheckBoxes) {
    if (vFlg) {
        $vCheckBoxes.prop("checked", true);
        $vCheckBoxes.each(function(){
            $vSelect.find("option[value='" + this.value + "']").prop("selected", true);
        });
        $vOption0.prop("selected", false);
    } else {
        $vCheckBoxes.prop("checked", false);
        $vCheckBoxes.each(function(){
            $vSelect.find("option[value='" + this.value + "']").prop("selected", false);
        });
        if ($vSelect.val() == null) {
            $vOption0.prop("selected", true);
        }
    }
    $vSelect.trigger("change");
}
<%
'************************************************************************
'*  JS関数名    : cfSetSelectedCodeToTextCode
'*  機能概要    : セレクトボックスで選択されたコードをコード入力テキストに設定する処理
'*  引数        : $selectbox : セレクトボックスのjQueryオブジェクト
'*              : $text_code : コード入力テキストのjQueryオブジェクト
'*  備考        : 
'*  更新履歴    : Rev 14.2.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
function cfSetSelectedCodeToTextCode($selectbox, $text_code) {
	var xValue = $selectbox.val() - 0;
	if (xValue > 0) {
		var xClassArray = $selectbox.find("option:selected").attr("class").split(" ");
		for (i in xClassArray) {
			if (xClassArray[i].indexOf("code_") == 0) {
				$text_code.val(xClassArray[i].substring(5));
				return;
			}
		}
	} else {
		$text_code.val("");
	}
}
<%
'************************************************************************
'*  JS関数名    : cfChoiceByText_(ID名)
'*  機能概要    : コード入力テキストの入力を元に検索する処理
'*  引数        : $selectbox      : セレクトボックスのjQueryオブジェクト
'*              : $text_code      : コード入力テキストのjQueryオブジェクト
'*              : vValidateType   : 入力チェック種別
'*              :                     1:コードチェック(1以上の数字のみ)
'*              :                     2:食材コードチェック(英数字と一部の記号)
'*              :                     3:半角文字チェック(英数字記号と半角カナ)
'*              :                     その他:何もしない
'*              : vValidateLength : 最大長byte（1以上の場合に有効）
'*  備考        : 
'*  更新履歴    : Rev 14.2.5   No.12_012 国分(受発注) 新規作成 by 吉村
'************************************************************************
%>
var apLockOfSetTextCodeToSelectbox = false;
function cfSetTextCodeToSelectbox($selectbox, $text_code, vValidateType, vValidateLength) {
	if (apLockOfSetTextCodeToSelectbox) return;
	try {
		var xChangeSelectbox = function($vSelectbox, $vOption) {
			if (!$vOption.prop("selected")) {
				$vOption.prop("selected", true);
				$vSelectbox.change();
			}
		};
		var $firstOption = $selectbox.find("option:first");
		apLockOfSetTextCodeToSelectbox = true;
		cfValidateSQL_jQueryObj($text_code);
		if ($text_code.val() - 0 > 0) {
			if ($text_code.val() == $selectbox.val()) {
				return;
			}
		} else {
			if ($selectbox.val() - 0 < 0) {
				return;
			}
		}
		switch (vValidateType - 0) {
		case 1:
			if (!cfValidateIsCode_jQueryObj($text_code,1)) {
				xChangeSelectbox($selectbox, $firstOption);
				return;
			}
			break;
		case 2:
			if (!cfValidateIsSyokuzaiCd_jQueryObj($text_code,"",true)) {
				xChangeSelectbox($selectbox, $firstOption);
				return;
			}
			break;
		case 3:
			if (!cfValidateIsHankaku_jQueryObj($text_code)) {
				xChangeSelectbox($selectbox, $firstOption);
				return;
			}
			break;
		}
		if (vValidateLength - 0 > 0) {
			if (vValidateType - 0 > 0) {
				if (!cfValidateHankakuLength_jQueryObj($text_code, vValidateLength)) {
					xChangeSelectbox($selectbox, $firstOption);
					return;
				}
			} else {
				if (!cfValidateZenkakuLength_ById($text_code, vValidateLength)) {
					xChangeSelectbox($selectbox, $firstOption);
					return;
				}
			}
		}
		var $option = $selectbox.find("option.code_" + $text_code.val() + ":first");
		if ($option.length > 0) {
			xChangeSelectbox($selectbox, $option);
		} else {
			xChangeSelectbox($selectbox, $firstOption);
		}
	} finally {
		apLockOfSetTextCodeToSelectbox = false;
	}
}
<%'JavaScript関数ここまで%>  
//-->
</script>

<%
	agbln_SelectboxParam_IncludedFlg = False
End Sub


Sub csFunctionLoadSelectCallBack_Param(ByVal vId_SelectBox, ByVal vAg_SetValue, ByVal vAg_IsValueUnique, ByVal vAg_InitFlag, ByVal vAg_DisabledFlag, ByVal vAg_LoadFlag, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csFunctionLoadSelectCallBack_Param()
'*  機能概要    : セレクトボックスのコールバックJavaScript関数の処理を作成
'*  引数        : ByVal vId_SelectBox     : セレクトボックスのID
'*              : ByVal vAg_SetValue      : 設定値
'*              : ByVal vAg_IsValueUnique : ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
'*              : ByVal vAg_InitFlag      : 初期表示フラグ
'*              : ByVal vAg_DisabledFlag  : 不活性フラグ
'*              : ByVal vAg_LoadFlag      : ロード中フラグ
'*              : ByVal vblnDebugMode     : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 13.8.5   No.13_002 アイビー向け開発 新規作成 by 吉村
'*              : Rev 13.9.17  vAg_SetValueの区切り文字修正「, 」または「,」 by 吉村
'*              : Rev 14.1.8   csFunctionLoadSelectCallBack_Param_Special対応 by 吉村
'************************************************************************
	Call csFunctionLoadSelectCallBack_Param_Special(vId_SelectBox, vAg_SetValue, vAg_IsValueUnique, vAg_InitFlag, vAg_DisabledFlag, vAg_LoadFlag, "0", vblnDebugMode)
End Sub


Sub csFunctionLoadSelectCallBack_Param_Special(ByVal vId_SelectBox, ByVal vAg_SetValue, ByVal vAg_IsValueUnique, ByVal vAg_InitFlag, ByVal vAg_DisabledFlag, ByVal vAg_LoadFlag, ByVal vNoSelectValue, ByVal vblnDebugMode)
'************************************************************************
'*  関数名      : Sub csFunctionLoadSelectCallBack_Param_Special()
'*  機能概要    : セレクトボックスのコールバックJavaScript関数の処理を作成
'*  引数        : ByVal vId_SelectBox     : セレクトボックスのID
'*              : ByVal vAg_SetValue      : 設定値
'*              : ByVal vAg_IsValueUnique : ValueTypeが一意性を持ち、日本語を含まない場合True(主キー・店舗INDEX等)
'*              : ByVal vAg_InitFlag      : 初期表示フラグ
'*              : ByVal vAg_DisabledFlag  : 不活性フラグ
'*              : ByVal vAg_LoadFlag      : ロード中フラグ
'*              : ByVal vNoSelectValue    : "選択無し"の値
'*              : ByVal vblnDebugMode     : デバッグモードフラグ
'*  備考        :
'*  更新履歴    : Rev 14.1.8   csFunctionLoadSelectCallBack_Paramから新規作成 by 吉村
'************************************************************************
%>
	if (status == "success") {
		<%' 初期ロードorリセット時の初期値取得 '%>
		if (<% = vAg_InitFlag %>) {
			try {
				var xArray;
				if ($("#<% = vId_SelectBox %>").prop("multiple")) {
					xArray = <% = vAg_SetValue %>.split(/,\ |,/);
				} else {
					$("#<% = vId_SelectBox %>").val(<% = vAg_SetValue %>);
					xArray = new Array(<% = vAg_SetValue %>);
				}
				var xNoSelect = true;
				for (xKey in xArray) {
					if (xArray[xKey] == "<% = vNoSelectValue %>") {
						xNoSelect = true;
						break;
					}
					if (xArray[xKey].length > 0) {
						if (<% = vAg_IsValueUnique %>) {
							if (xArray[xKey] == "0") {
								$("#idOption0_<% = vId_SelectBox %>").prop("selected", true);
							} else {
								$("#idOption_<% = vId_SelectBox %>_" + xArray[xKey]).prop("selected", true);
							}
						} else {
							$("#<% = vId_SelectBox %>").find("option[value='" + xArray[xKey] + "']").prop("selected", true);
						}
						xNoSelect = false;
					}
				}
				if (!xNoSelect && $("#<% = vId_SelectBox %> > option:selected").length == 0) {
					xNoSelect = true;
				}
				if (xNoSelect) {
					$("#<% = vId_SelectBox %>").find("option").prop("selected", false);
					$("#<% = vId_SelectBox %> > option:first").prop("selected", true);
				}
				$("#<% = vId_SelectBox %>").get(0).scrollTop = 0;
			} catch (e) {
				<% If vblnDebugMode Then %>
				try {
					alert("InitializeError : name=" + e.name + " : message=" + e.message + " : number=" + e.number + " : description=" + e.description);
				} catch (e) {
				}
				<% End If %>
			}
		} else {
			$("#<% = vId_SelectBox %> > option:first").prop("selected", true);
		}
		<%' セレクトボックス無効化解除 '%>
		if (!<% = vAg_DisabledFlag %>) {
			$("#<% = vId_SelectBox %>").prop("disabled", false);
		}
		<%' セレクトボックス変更イベントの起動 '%>
		$("#<% = vId_SelectBox %>").trigger("change");
		
		<%' 初期表示フラグを解除 '%>
		<% = vAg_InitFlag %> = false;
	} else {
		<%' ajaxエラー '%>
		<% If vblnDebugMode Then %>
		$("div.divMain").html(text);
		<% Else %>
		<%'F12開発者ツールのコンソールにエラー内容を出力 '%>
		if (window.console) {
			window.console.log(text);
		}
		<% End If %>
	}
	<% = vAg_LoadFlag %> = false;
<%
End Sub
%>
