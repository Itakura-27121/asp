<%@ Language=VBScript %>
<% Option Explicit
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common_t/include.asp"-->
<!--#INCLUDE FILE="common.asp"-->
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : Rev.12.6.22 新規作成 by 田坂
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'*              : Rev 24.7.25  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
	if cfConnectDatabase = false then	'DB接続
		agintError = 99
		call asErrorHTML
	else
		'メイン処理
		call asMain		
		call cfCloseDatabase	'DB接続解除
	end if

Sub asMain

	call csGetCookie
	call csSetCookie
	
	'HTML生成
	call asCreateHTML

End Sub

Sub asCreateHTML()
'************************************************************************
'*  関数名      : asCreateHTML() 
'*  機能概要    : HTMLを生成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : Rev 12.6.11 新規作成 by 田坂
'*              : Rev 21.10.29 No.234 ASPIT受注売掛機能のマルチブラウザ検証対応・No3-4 by 吉村
'*              : Rev 24.7.25  V2A9-856 iOS17・Android13対応（s-1248） by 堺
'************************************************************************
Dim xJavaSelIdx
Dim xHBunrui
%>

<html>

<%Call asCreateHtml_Head %>

<body>
	<form action="meisai.asp" method="POST" name="frmKensaku" target="fraList">
	
	<table WIDTH="295px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
	<tr height="18px">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap colspan="2" align="center">
			<font color="white">表示条件</font>
        </td>
    </tr>
    <% If Session("wk_BrcCD") = "0" Then %>
        <!--営業所選択無しログイン時のみ表示-->
<!--営業所名-->
	    <tr height="22px">
		    <td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap>
			    <font color="white">営業所名</font></td>
		    <td NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" nowrap id="tdEigyoushoSelect">
			    <select id="idEigyoushoSelect"style="WIDTH: 100%">
			    </select>
            </td>
        </tr>
    <% End If %>
<!--企業名-->
	<tr height="22px">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap>
			<font color="white">企業名</font>
        </td>
		<td NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" nowrap id="tdKigyouSelect">
			<select id="idKigyouSelect"style="WIDTH: 100%">
			</select>
        </td>
    </tr>
<!--店舗名-->
	<tr height="22px">
		<td bgcolor="<% = REFFER_TABLE_TITLE_SEARCH %>" nowrap style="cursor:pointer;" id=idTdTenpoSearch>
			<font color="white">店舗名</font>
			<img src="../images/megane.gif" id="BtnTenpoSearch" alt="店舗検索" WIDTH="15" HEIGHT="14">
        </td>
		<td NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" nowrap id="tdTenpoSelect">
            <select id="idTenpoSelect"style="WIDTH: 100%">
            </select>
        </td>
    </tr>
<!--部門名-->
	<tr height="22px">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap>
			<font color="white">部門名</font>
        </td>
		<td NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" nowrap id="tdBumonSelect">
			<select id="idBumonSelect" style="WIDTH: 100%">
            </select>
        </td>
    </tr>
<!--科目データ-->
	<tr height="22px">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap>
			<font color="white">科目指定</font>
        </td>
		<td NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" nowrap id="tdKamokuSelect">
			<select id="idKamokuSelect" style="WIDTH: 100%">
            </select>
        </td>
    </tr>
<!--納品日-->
	<tr height="22px">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap>
			<font color="white" id="idDate">納品日</font>
        </td>
		<td NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" nowrap>
			<% call asCreateHTML_Nouhinbi %>
        </td>
    </tr>
<!--数量単位-->
	<tr height="22px">
		
		<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap>
			<font color="white">数量単位</font>
        </td>
		<td NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" nowrap>
        	<input type="radio" name="rdoSuuryouTanni" id="rdoSuuryouTanni_1" value="<%= P_CON_SUURYOUTANNI_SHUKKA%>" checked="checked"/>
        	<label for="rdoSuuryouTanni_1">出荷単位</label>
        	<input type="radio" name="rdoSuuryouTanni" id="rdoSuuryouTanni_2" value="<%= P_CON_SUURYOUTANNI_JUTYUU%>"/>
        	<label for="rdoSuuryouTanni_2">受注単位</label>
        </td>
    </tr>
	</table>
	<br>
	<table WIDTH="295px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
<!--表示件数-->
	<tr height="22px">
		<td width="55px" align="left" bgcolor="<% = REFER_TABLE_TITLE %>"><font color="white">表示件数</font></td>
		<td align="left" bgcolor="<% = REFER_TABLE_FIELD %>">
			<select size="1" id="idKensuSelect" name="selKensu" style="HEIGHT: 22px; WIDTH: 50x">
			<option value="5">5</option>
			<option value="10" selected>10</option>
			<option value="15">15</option>
			<option value="20">20</option>
			<option value="25">25</option>
			</select><font color="black">件</font>
        </td>
    </tr>
	<tr height="18px">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap colspan="2" align="center">
			<font color="white">絞込条件</font>
        </td>
    </tr>
<!--発注分類-->
	<tr height="22px">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" height="10px" nowrap>
			<font color="white">発注分類</font>
        </td>
		<td NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" nowrap id="tdHattyuBunruiSelect">
			<select id="idHattyuBunruiSelect" style="WIDTH: 100%">
        </select>
        </td>
    </tr>
<!--大分類-->
	<tr height="22px">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap>
			<font color="white">大分類</font>
        </td>
		<td NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" nowrap id="tdDaibunruiSelect">
			<select id="idDaibunruiSelect" style="WIDTH: 100%">
            </select>
        </td>
    </tr>
<!--食材コード-->
	<tr height="22px">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap>
			<font color="white">食材コード</font>
        </td>
		<td NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" nowrap>
			<input type="text" name="txtFromCd" maxlength="13" style="width:98px; text-align:right;ime-mode: disabled;">～
            <input type="text" name="txtToCd" maxlength="13" style="width:98px; text-align:right;ime-mode: disabled;">
		</td>
    </tr>
<!--食材名称-->
	<tr height="22px">
		<td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap>
			<font color="white">食材名称</font>
        </td>
		<td NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" nowrap>
			＊<input type="text" name="txtSyokuzaiNm" maxlength="50" style="width:185px">＊
        </td>
    </tr>
<!--配送パターン-->
	<tr height="22px">
		<td bgcolor="<% = REFER_TABLE_TITLE %>"  nowrap>
			<font color="white">配送パターン</font>
        </td>
		<td NOWRAP bgcolor="<% = REFER_TABLE_FIELD %>" nowrap id="tdHaisouPatternSelect">
			<select id="idHaisouPatternSelect" style="WIDTH: 100%">
        </select>
        </td>
    </tr>
	</table>
	<br>
<!--表示順位-->
	<table WIDTH="295px" BORDER="1" CELLSPACING="1" CELLPADDING="0" bordercolor="<% = REFER_TABLE_BORDERCOLOR %>" bordercolordark="<% = REFER_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = REFER_TABLE_BORDERCOLORLIGHT %>">
	    <tr height="18px">
		    <td bgcolor="<% = REFER_TABLE_TITLE %>" nowrap colspan="2" align="center">
			    <font color="white">表示順</font>
            </td>
        </tr>
	    <tr height="22px" bgcolor="<% = REFER_TABLE_FIELD %>">
		    <td nowrap width="30" align="center">
        	    <input type="radio" name="rdoSort" id="rdoSort_1" value="<%= P_CON_SORT_ORDERBOOK%>" checked="checked"/>
            </td>
		    <td align="left">
        	    <label for="rdoSort_1">発注分類CD,優先順位,大分類CD,中分類CD,食材CD</label>
            </td>
        </tr>
	    <tr height="22px" bgcolor="<% = REFER_TABLE_FIELD %>">
		    <td nowrap width="30" align="center">
        	    <input type="radio" name="rdoSort" id="rdoSort_2" value="<%= P_CON_SORT_YUSEN_DAIBUNRUI_SHOKUZAI%>"/>
            </td>
		    <td nowrap align="left">
        	    <label for="rdoSort_2">発注分類CD,優先順位,大分類CD,食材CD</label>
            </td>
        </tr>
	    <tr height="22px" bgcolor="<% = REFER_TABLE_FIELD %>">
		    <td nowrap width="30" align="center">
        	    <input type="radio" name="rdoSort" id="rdoSort_3" value="<%= P_CON_SORT_SHOKUZAICODE%>"/>
            </td>
		    <td nowrap align="left">
        	    <label for="rdoSort_3">食材CD</label>
            </td>
        </tr>
	    <tr height="22px" bgcolor="<% = REFER_TABLE_FIELD %>">
		    <td nowrap width="30" align="center">
        	    <input type="radio" name="rdoSort" id="rdoSort_4" value="<%= P_CON_SORT_SHOKUZAIMEISHOU%>"/>
            </td>
		    <td nowrap align="left">
        	    <label for="rdoSort_4">食材名称</label>
            </td>
        </tr>
	</table>

    <input type="hidden" id="SearchStartTime" name="hidSearchStartTime"/>
    <input type="hidden" name="selPage" value="1">
    <input type="hidden" name="hidPageHoukou" value="0">
    <input type="hidden" name="hidSearchKubun">
    <input type="hidden" name="hidHattyuuBunruiKubun">
	</form>
</body>
<script type="text/javascript" src="../../common/javascript/jquery.js"></script>
<script type="text/javascript" src="../../../food/common_t/js_common.js?Rev=<%= COMMON_T_JS_REVISION %>"></script>
<script type="text/javascript">

    //=================================================
    // 画面ロード時
    //=================================================
    $(function () {

        //クッキー取得
        asjLoadCookieData();

        //営業所選択無しログイン時のみ
	    if ("<%= Session("wk_BrcCD") %>" == "0"){
            //営業所セレクト選択肢を取得
            asjLoadEigyoushoSelect();

            //営業所セレクト変更時(マウス)
            $("#idEigyoushoSelect").live("change", function(){
                //店舗サブウィンドウを閉じる
                asWindowClose();
                //店舗セレクトを更新
                asjLoadTenpoSelect();
            });
            //営業所セレクト変更時(キーボード)
            $("#idEigyoushoSelect").live("keyup", function(){
                //店舗サブウィンドウを閉じる
                asWindowClose();
                //店舗セレクトを更新
                asjLoadTenpoSelect();
            });
        };

        //企業セレクト選択肢を取得
        asjLoadKigyouSelect();

        //企業セレクト変更時(マウス)
        $("#idKigyouSelect").live("change", function(){
            //店舗サブウィンドウを閉じる
            asWindowClose();
            //店舗セレクトを更新
            asjLoadTenpoSelect();
            //科目セレクトを更新
            asjLoadKamokuSelect();
            //配送パターンセレクトを更新
            asjLoadHaisouPatternSelect();
        });
        //企業セレクト変更時(キーボード)
        $("#idKigyouSelect").live("keyup", function(){
            //店舗サブウィンドウを閉じる
            asWindowClose();
            //店舗セレクトを更新
            asjLoadTenpoSelect();
            //科目セレクトを更新
            asjLoadKamokuSelect();
            //配送パターンセレクトを更新
            asjLoadHaisouPatternSelect();
        });

        //店舗セレクト変更時(マウス)
        $("#idTenpoSelect").live("change", function(){
            //部門セレクト選択肢取得
            asjLoadBumonSelect();
        });
        //店舗セレクト変更時(キーボード)
        $("#idTenpoSelect").live("keyup", function(){
            //部門セレクト選択肢取得
            asjLoadBumonSelect();
        });

        //部門セレクト変更時(マウス)
        $("#idBumonSelect").live("change", function(){
            //発注分類セレクト選択肢取得
            asjLoadHattyuBunruiSelect();
        });
        //部門セレクト変更時(キーボード)
        $("#idBumonSelect").live("keyup", function(){
            //発注分類セレクト選択肢取得
            asjLoadHattyuBunruiSelect();
        });

        //店舗検索めがね押下時
	    $("#idTdTenpoSearch").click(function(){
            asTenpoSearchOnClick();
	    });

        //曜日をセット
        afGetYoubi();

        //ウィンドウアンロード時に店舗サブウィンドウを閉じる
        $(window).unload(function(){
            asWindowClose();
        });

        //タイムアウト時間を10秒に設定
	    $.ajaxSetup({timeout:10000});
    })

var jLoadingCounter = 0;
//セレクト共通事前処理
function asjSelectCommonInit() {
    if (parent.fraCommand.imgKensaku) {
        if (jLoadingCounter == 0) {
            parent.fraCommand.asjButtonDisabled();
        }
    }
    
    jLoadingCounter += 1;
}

var jKamokuEnableFlg = true;
//セレクト共通コールバック
function csjSelectCommonCallBack(jText) {
	//Ajax用セッションタイムアウトチェック
	if (!csSessionCheck_Ajax(jText)) {
	　　return false;
	}
    
    jLoadingCounter -= 1;
    if (jLoadingCounter == 0) {
        if (jKamokuEnableFlg) {
            parent.fraCommand.asjButtonEnabled();
            //parent.fraCommand.location.href = "command.asp";
        }
    }
    return true;
}

//=================================================
// 営業所セレクト選択肢を取得
//=================================================
function asjLoadEigyoushoSelect(){

    //セレクト共通事前処理
    asjSelectCommonInit();

	// Ajax処理実施
	$("#tdEigyoushoSelect").load
		("ajax.asp"
		 , { processing : <%= P_CON_PHASE_LOAD_SELECT_EIGYOUSHO %>
           }
         , function(text, status) {
	            if (!csjSelectCommonCallBack(text)) {
	　　            return;
	            }
				cfLoadEigyoushoSelect_CallBack(text, status);
			}
        );
}

// 営業所セレクトコールバック
function cfLoadEigyoushoSelect_CallBack(text, status) {

}

//=================================================
// 企業セレクト選択肢を取得
//=================================================
function asjLoadKigyouSelect(){
    //セレクト共通事前処理
    asjSelectCommonInit();

	// Ajax処理実施
	$("#tdKigyouSelect").load
		("ajax.asp"
		 , { processing : <%= P_CON_PHASE_LOAD_SELECT_KIGYOU %>
           }
         , function(text, status) {
	            if (!csjSelectCommonCallBack(text)) {
	　　            return;
	            }
				cfLoadKigyouSelect_CallBack(text, status);
			}
        );
}

// 企業セレクトコールバック
function cfLoadKigyouSelect_CallBack(text, status) {
    //店舗セレクト選択肢取得
    asjLoadTenpoSelect();
    //科目セレクト選択肢取得
    asjLoadKamokuSelect();
    //配送パターンセレクト選択肢取得
    asjLoadHaisouPatternSelect();
}

//=================================================
// 店舗セレクト選択肢を取得
//=================================================
function asjLoadTenpoSelect(){
    var jEigyoushoCode

    //セレクト共通事前処理
    asjSelectCommonInit();

	// 店舗セレクト無効化
	$("#idTenpoSelect").attr("disabled", "disabled");

	if ("<%= Session("wk_BrcCD") %>" == "0"){
        //営業所選択無しログイン時
        jEigyoushoCode = String($("#idEigyoushoSelect option:selected").val());
    }else{
        //営業所選択有りログイン時
        jEigyoushoCode = "<%= Session("wk_BrcCD") %>";
    }

	// Ajax処理実施
	$("#tdTenpoSelect").load
		("ajax.asp"
		 , { processing		: <%= P_CON_PHASE_LOAD_SELECT_TENPO %>
		    , KigyouCode    : String($("#idKigyouSelect option:selected").val())
		    , EigyoushoCode : jEigyoushoCode
           }
         , function(text, status) {
	            if (!csjSelectCommonCallBack(text)) {
	　　            return;
	            }
				cfLoadTenpoSelect_CallBack(text, status);
			}
        );
}

// 店舗セレクトコールバック
function cfLoadTenpoSelect_CallBack(text, status) {
    //Ajaxで取得できなかった場合、読みなおす
    if (text.indexOf('idTenpoSelect') == -1) {
        asjLoadKigyouSelect();
    }

    //部門セレクト選択肢取得
    asjLoadBumonSelect();
}

//=================================================
// 部門セレクト選択肢を取得
//=================================================
function asjLoadBumonSelect(){
    //セレクト共通事前処理
    asjSelectCommonInit();

	// 部門セレクト無効化
	$("#idBumonSelect").attr("disabled", "disabled");

	// Ajax処理実施
	$("#tdBumonSelect").load
		("ajax.asp"
		 , { processing		: <%= P_CON_PHASE_LOAD_SELECT_BUMON %>
		    , KigyouCode    : String($("#idKigyouSelect option:selected").val())
		    , TenpoCode     : String($("#idTenpoSelect option:selected").val())
           }
         , function(text, status) {
	            if (!csjSelectCommonCallBack(text)) {
	　　            return;
	            }
				cfLoadBumonSelect_CallBack(text, status);
			}
        );
}

// 部門セレクトコールバック
function cfLoadBumonSelect_CallBack(text, status) {
    //発注分類セレクト選択肢取得
    asjLoadHattyuBunruiSelect();
}

//=================================================
// 科目セレクト選択肢を取得
//=================================================
function asjLoadKamokuSelect(){
    //セレクト共通事前処理
    asjSelectCommonInit();

	// 科目セレクト無効化
	$("#idKamokuSelect").attr("disabled", "disabled");

	// Ajax処理実施
	$("#tdKamokuSelect").load
		("ajax.asp"
		 , { processing		: <%= P_CON_PHASE_LOAD_SELECT_KAMOKU %>
		    , KigyouCode    : String($("#idKigyouSelect option:selected").val())
           }
         , function(text, status) {
	            if (!csjSelectCommonCallBack(text)) {
	　　            return;
	            }
				cfLoadKamokuSelect_CallBack(text, status);
			}
        );
}

// 科目セレクトコールバック
function cfLoadKamokuSelect_CallBack(text, status) {
    //取得できなかった場合、検索ボタン押下不可
    if (text.indexOf('idKamokuSelect') == -1) {
        jKamokuEnableFlg = false;
        parent.fraCommand.asjButtonDisabled();
    }else {
        jKamokuEnableFlg = true;
        //大分類セレクト選択肢取得
        asjLoadDaibunruiSelect();
    }
}

//=================================================
// 発注分類セレクト選択肢を取得
//=================================================
function asjLoadHattyuBunruiSelect(){
    //セレクト共通事前処理
    asjSelectCommonInit();

	// 発注分類セレクト無効化
	$("#idHattyuBunruiSelect").attr("disabled", "disabled");

	// Ajax処理実施
	$("#tdHattyuBunruiSelect").load
		("ajax.asp"
		 , { processing		: <%= P_CON_PHASE_LOAD_SELECT_HATTYUBUNRUI %>
		    , KigyouCode    : String($("#idKigyouSelect option:selected").val())
		    , TenpoCode     : String($("#idTenpoSelect option:selected").val())
		    , BumonCode     : String($("#idBumonSelect option:selected").val())
           }
         , function(text, status) {
	            if (!csjSelectCommonCallBack(text)) {
	　　            return;
	            }
				cfLoadHattyuBunruiSelect_CallBack(text, status);
			}
        );
}

// 発注分類セレクトコールバック
function cfLoadHattyuBunruiSelect_CallBack(text, status) {
    //Ajaxで取得できなかった場合、読みなおす
    if (text.indexOf('idHattyuBunruiSelect') == -1) {
        asjLoadKigyouSelect();
    }
}

//=================================================
// 大分類セレクト選択肢を取得
//=================================================
function asjLoadDaibunruiSelect(){
    //セレクト共通事前処理
    asjSelectCommonInit();

	// 大分類セレクト無効化
	$("#idDaibunruiSelect").attr("disabled", "disabled");

	// Ajax処理実施
	$("#tdDaibunruiSelect").load
		("ajax.asp"
		 , { processing		: <%= P_CON_PHASE_LOAD_SELECT_DAIBUNRUI %>
		    , KigyouCode    : String($("#idKigyouSelect option:selected").val())
		    , KamokuCode    : String($("#idKamokuSelect option:selected").val())
           }
         , function(text, status) {
	            if (!csjSelectCommonCallBack(text)) {
	　　            return;
	            }
				cfLoadDaibunruiSelect_CallBack(text, status);
			}
        );
}

// 大分類セレクトコールバック
function cfLoadDaibunruiSelect_CallBack(text, status) {

}

//=================================================
// 配送パターンセレクト選択肢を取得
//=================================================
function asjLoadHaisouPatternSelect(){
    //セレクト共通事前処理
    asjSelectCommonInit();

	// 配送パターンセレクト無効化
	$("#idHaisouPatternSelect").attr("disabled", "disabled");

	// Ajax処理実施
	$("#tdHaisouPatternSelect").load
		("ajax.asp"
		 , { processing		: <%= P_CON_PHASE_LOAD_SELECT_HAISOUPATTERN %>
		    , KigyouCode    : String($("#idKigyouSelect option:selected").val())
           }
         , function(text, status) {
	            if (!csjSelectCommonCallBack(text)) {
	　　            return;
	            }
				cfLoadHaisouPatternSelect_CallBack(text, status);
			}
        );
}

// 配送パターンセレクトコールバック
function cfLoadHaisouPatternSelect_CallBack(text, status) {

}


//曜日名表示
function afGetYoubi()
{
	frmKensaku.hidBaseDay.value=frmKensaku.selYear.value + '/' + frmKensaku.selMonth.value + '/' + frmKensaku.selDay.value
	<% csGetDayname "document.frmKensaku.selYear", _
					"document.frmKensaku.selMonth", _
					"document.frmKensaku.selDay","idYoubi" %>
	return true;
}

//店舗検索 OnClick処理
function asTenpoSearchOnClick(){
var jTempEigyoushoCode
	//ｻﾌﾞｳｨﾝﾄﾞｳClose
	asWindowClose();
	//ｻﾌﾞｳｨﾝﾄﾞｳOpne

    if (<%=Session("WK_BrcCD")%> == '0') {
        jTempEigyoushoCode = $("#idEigyoushoSelect option:selected").val();
    }else {
        jTempEigyoushoCode = <%=Session("WK_BrcCD")%>;
    }

	csOpenTenpoSubWin("idTenpoSelect",$("#idKigyouSelect option:selected").val(),jTempEigyoushoCode);
}

var subWin;
//ｻﾌﾞｳｨﾝﾄﾞｳClose処理
function asWindowClose()
{
	if (subWin!=null){
		subWin.close();
	}
}

//店舗検索ｻﾌﾞｳｨﾝﾄﾞｳ
function csOpenTenpoSubWin(jTenpoCode,jKigyoCode,jEigyoushoCode){
var url	

	url = 'tenpo_search/tenpo_serch.asp?selTenpo=' + jTenpoCode + '&selKigyo=' + jKigyoCode + '&selEigyousho=' + jEigyoushoCode;
	option = 'width=520,height=550px,'
	option = option + 'toolbar=no,menubar=no,scrollbar=no,'
	option = option + 'status=no,location=no,resizable=yes'

	subWin = window.open(url,'subWindow',option)
}

//=================================================
// クッキー取得処理
//=================================================
function asjLoadCookieData() {
	
	// 数量単位
	asjLoadCookieData_rdo("rdoSuuryouTanni",2)
	
    // 表示件数
    asjLoadCookieData_select("idKensuSelect");

	// 表示順
	asjLoadCookieData_rdo("rdoSort",4);
}

//=================================================
// クッキー取得処理(ラジオボタン)
//=================================================
function asjLoadCookieData_rdo(jId,jMax){
var xValue
var re

	xValue = csGetCookie(jId);
    re = new RegExp("[1-" + jMax + "]");
	if (!re.test(xValue)){
        return;
	}

	$("#" + jId + "_" + xValue).attr('checked', 'checked');
	$("#" + jId + "_" + xValue).click();
}

//=================================================
// クッキー取得処理(セレクトボックス)
//=================================================
function asjLoadCookieData_select(jId){
var xValue;
	xValue = csGetCookie(jId);
	if (xValue != "") {
        $("#"+jId).val(xValue);
	}
}

//=================================================
// クッキー保存処理
//=================================================
function asjSaveCookieData() {
	// 数量単位
	asjSetCookieData_rdo("rdoSuuryouTanni");

	// 表示件数
	asjSetCookieData_select("idKensuSelect");

	// 表示順
	asjSetCookieData_rdo("rdoSort");
}

//=================================================
// クッキー保存処理(ラジオボタン)
//=================================================
function asjSetCookieData_rdo(jId){
	csSetCookie(jId, $("input[name=" + jId + "]:checked").val());
}

//=================================================
// クッキー保存処理(セレクトボックス)
//=================================================
function asjSetCookieData_select(jId){
	csSetCookie(jId, $("#"+jId).val());
}

</script>
</html>
<%
End Sub

Sub asCreateHTML_Nouhinbi()
'************************************************************************
'*  関数名　　: asCreateHTML_Nouhinbi() 
'*  機能概要　: HTMLを生成(納品日)
'*  引数　　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev.12.6.22 新規作成 by 田坂
'************************************************************************
Dim xNow
Dim xYear
Dim xMonth
Dim xDay
Dim xIdx

    'システム日+1
    xNow = cfSetDatetime()
    xNow = Format(dateadd("d",1,xNow),"yyyy/mm/dd")

	'年月日ｾｯﾄ
	xYear = Year(xNow)
	xMonth = Month(xNow)
    xDay = Day(xNow)

%>	
	<!--年セット-->
		<select size="1" id="Select2" name="selYear" style="HEIGHT: 22px; WIDTH: 55px" onchange="afGetYoubi();">
	<%	for xIdx = Year(Now)-1 to Year(Now)+1
			if cint(xIdx) = cint(xYear) then %>
			    <option selected value="<%=xIdx%>"><%=xIdx%></option>
		<%  else %>        
		        <option value="<%=xIdx%>"><%=xIdx%></option>
		<%  end if
		next %>
		</select>年
	<!--月セット-->
		<select size="1" id="Select3" name="selMonth" style="HEIGHT: 22px; WIDTH: 40px" onchange="afGetYoubi();">		
	<%	for xIdx = 1 to  12
			if cint(xIdx) = cint(xMonth) then %>
			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%	else %>        
		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%  end if
		next %>
		</select>月		
	<!--日セット-->
		<select size="1" id="Select4" name="selDay" style="HEIGHT: 22px; WIDTH: 40px"	onchange="afGetYoubi();">
		
	<%	for xIdx = 1 to  31
			if cint(xIdx) = cint(xDay) then %>
			    <option selected value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%  else  %>        
		        <option value="<%=cfZeroFmt(xIdx,2)%>"><%=xIdx%></option>
		<%  end if
		next %>
		</select>日&nbsp;<font id="idYoubi"></font>
		<input type="hidden" name="hidBaseDay">
		<input type="hidden" name="hidToDay" value="<%=xNow%>">
<%
End Sub
%>

