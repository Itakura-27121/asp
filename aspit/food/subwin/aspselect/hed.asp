<%@ Language=VBScript %><% Option Explicit %>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/multidevice.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common.asp"-->
<!--#INCLUDE FILE="../../common_t/selectbox_param/common_js.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_html.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_view.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_print.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_sub.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_vbscript_core.asp"-->
<!--#INCLUDE FILE="../../common_t/vbs_const.asp"-->			
<!--#INCLUDE FILE="../../common_t/vbs_message.asp"-->		
<!--#INCLUDE FILE="firstSelect_js.asp"-->
<!--#INCLUDE FILE="secondSelect_js.asp"-->
<HTML>
<!--
<HEAD>
<%'2001/04/17 METAﾀｸﾞの位置変更　by 林田%>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE></TITLE>
</HEAD>-->
<LINK rel="StyleSheet" type="text/css" href="<% = SUBWIN_STYLESHEET %>">
<LINK rel="StyleSheet" type="text/css" href="program.css?Rev=17.2.20a">

<%
Dim agstrSearchNm
'2009/09/09 edit 店舗、店舗区分、営業所での検索機能追加 by oba
'2017/02/20 Rev 17.2.20 管理者画面の企業・仕入先・メーカー検索画面のレスポンス改善  by 酒匂

Dim agstrComCdNm
Dim agstrComNm
Dim agstrBrcCdNm
Dim agstrBrcNm
Dim agstrBrcMaxLength
Dim apstrJouiTitle		'ﾀｲﾄﾙ用変数
Dim apstrKaiTitle		'ﾀｲﾄﾙ用変数
	
	if Request.QueryString("hidPhase")=CON_SIIRE then
		agstrSearchNm="仕入先検索"
		agstrComCdNm="仕入先ｺｰﾄﾞ"
		agstrComNm  ="仕入先名称"
		agstrBrcCdNm="営業所ｺｰﾄﾞ"
		agstrBrcNm  ="営業所名称"
		agstrBrcMaxLength = "3"
	'ADD Rev 9.4.6 by doi
	elseif Request.QueryString("hidPhase")=CON_MAKERKBN then
		agstrSearchNm="メーカー検索"
		agstrComCdNm="コード"
		agstrComNm  ="名称"
	else
		agstrSearchNm="企業検索"
		agstrComCdNm="企業ｺｰﾄﾞ"
		agstrComNm  ="企業名称"
		agstrBrcCdNm="店舗ｺｰﾄﾞ"
		agstrBrcNm  ="店舗名称"
		agstrBrcMaxLength = "4"
	end if
	
	'メイン
	call asMain

Sub asMain()
    
    agblnDebugMode = false

	'セッションチェック
	if not cfSessionChk then exit sub

    Dim xImageWaitTop
    Select CASE Request.QueryString("hidPhase") 
	CASE CON_HONBU
        xImageWaitTop = "180px"
    CASE CON_SIIRE
        xImageWaitTop = "165px"
    CASE CON_MAKERKBN
        xImageWaitTop = "100px"
    End Select

	'HTML文作成

    '--------------------------------------------------
    ' 検索条件入力部
    '--------------------------------------------------
%>
        <div id="divSearch" style="height:auto;margin-top:10px;">
            <% Call asEditSearchHTML() %>
        </div>
<%
    '--------------------------------------------------
    ' 明細表示部
    '--------------------------------------------------
%>
        <div id="divMeisai" style="height:auto;margin-top:30px;display:none">
            <% Call asEditResultHTML() %>
        </div>
    
<%
    '--------------------------------------------------
    ' メッセージ表示部
    '--------------------------------------------------
%>
        <div id="idCommonMessageBlock" class="nodisp messageBlock" style="margin-top:20px;margin-left:20px; margin-bottom:20px;font-weight:bold;color:red;">
            <div class="forMessage" id="spanJyokenMessage" style="width:450px; text-align:center;"></div>
        </div>
<%
    '--------------------------------------------------
    ' 待機画像表示部
    '--------------------------------------------------
%>
        <div id="idAjaxWaitGif" style="position:absolute; top:<%=xImageWaitTop%>;left:220px; display:none;">
			<table class="tbl_radius tbl_border" align="center">
			<tr><td style="padding:10px; background: white;">
				<img src="<%=G_CON_IMG_ICON_AJAX_WAIT%>">
			</td></tr>
			</table>
		</div>

<%
    '--------------------------------------------------
    ' Javascript読み込み
    '--------------------------------------------------
    Call asCreateJavascriptHtml
%>
	</BODY>
	</HTML>

<%
end sub
%>

<%
Sub asEditSearchHTML()
'************************************************************************
'*  関数名　　: Sub asEditSearchHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索部HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2017/02/20 Rev 17.2.20 管理者画面の企業・仕入先・メーカー検索画面のレスポンス改善  by 酒匂
'*          　: Rev 17.4.4 オートコンプリート対応 by tamura
'************************************************************************
%>
	<BODY bgcolor="papayawhip" onload="frmSearch.txtFrom.focus();">

	<FORM action="../null.asp" method="post" name="frmSearch" id="frmSearch" target="iFrameAutoCompleteRegist">
	<table WIDTH="450px" height=20px  BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>  align="center">
		<TR bgcolor=<% = SUBWIN_TABLE_TITLE %>>
			<TD ALIGN="center"><FONT color=white><%=agstrSearchNm%></FONT></TD>
		</TR>
	</TABLE>
			
	<table WIDTH="450px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %> align="center">
		<TR>
			<TD NOWRAP WIDTH=70px bgcolor=<% = SUBWIN_TABLE_TITLE %>>
				<FONT color=white><%=agstrComCdNm%></FONT>
			</TD>
			<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >

                <div id="idCodeText" class="left wrapTxtCodeFrom">
                    <input type="text" id="txtFrom" name="txtFrom" class="txtCodeHead" maxlength="8" value=""  
                        onKeyDown="asOnEnter_KeyDown(this)" onKeyUp="asOnEnter(this);" style="text-align: right;ime-mode: disabled;width: 63px"/>
                </div>
                <div id="idCodeTextTo" class="left wrapTxtCodeTo" >
                　       ～　
                    <input type="text" id="txtTo" name="txtTo" class="txtCodeHead" maxlength="8" value=""  
                        onKeyDown="asOnEnter_KeyDown(this)" onKeyUp="asOnEnter(this);"style="text-align: right;ime-mode: disabled;width: 63px"/>
                </div>
                <div id="idFirstCodeShiteiMethod" class="left wrapShiteiMethod">
                    <label for="lngFirstCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                        <input type="radio" name="lngFirstCodeShiteiMethod"
                            id="lngFirstCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                            value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>" checked
                            onclick="asChangeFirstCodeShiteiMethod()" onKeyUp="asOnEnter(this);"
                            />値指定
                    </label>
                    <label for="lngFirstCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                        <input type="radio" name="lngFirstCodeShiteiMethod"
                            id="lngFirstCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                            value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                            onclick="asChangeFirstCodeShiteiMethod()" onKeyUp="asOnEnter(this);"
                            />範囲指定
                    </label>
                </div>            
            
            </TD>
		</TR>
		<TR>
			<TD NOWRAP WIDTH=70px bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white><%=agstrComNm%></FONT></TD>
			<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
				＊<INPUT type="text" name="txtKana" id="txtKana" class="txtNameHead"
                    onKeyDown="asOnEnter_KeyDown(this)" onKeyUp="asOnEnter(this);"  maxlength="50" style="text-align: left;ime-mode: active;width: 330px;">＊
			</TD>
		</TR>
		<%select case Request.QueryString("hidPhase")%>
		<%case CON_HONBU,CON_SIIRE   '企業、仕入先のときは、店舗、営業所検索機能表示  Rev 9.9.9 by ooba%>
		<TR>
			<TD NOWRAP WIDTH=70px bgcolor=<% = SUBWIN_TABLE_TITLE %>>
				<FONT color=white><%=agstrBrcCdNm%></FONT>
			</TD>
			<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
               <div id="idSecondCodeText" class="left wrapTxtCodeFrom">
                    <input type="text" id="txtBrcFrom" name="txtBrcFrom" class="txtCodeHead" maxlength="<% cwStr(agstrBrcMaxLength) %>" value="" 
                        onKeyDown="asOnEnter_KeyDown(this)" onKeyUp="asOnEnter(this);" style="text-align: right;ime-mode: disabled;width: 63px"/>
                </div>
                <div id="idSecondCodeTextTo" class="left wrapTxtCodeTo" >
                　       ～　
                    <input type="text" id="txtBrcTo" name="txtBrcTo" class="txtCodeHead" maxlength="<% cwStr(agstrBrcMaxLength) %>" value="" 
                        onKeyDown="asOnEnter_KeyDown(this)" onKeyUp="asOnEnter(this);" style="text-align: right;ime-mode: disabled;width: 63px"/>
                </div>

                <div id="idSecondCodeShiteiMethod" class="left wrapShiteiMethod">
                    <label for="lngSecondCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>">
                        <input type="radio" name="lngSecondCodeShiteiMethod"
                            id="lngSecondCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>"
                            value="<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>" checked
                            onclick="asChangeSecondCodeShiteiMethod()" onKeyUp="asOnEnter(this);"
                            />値指定
                    </label>
                    <label for="lngSecondCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>">
                        <input type="radio" name="lngSecondCodeShiteiMethod"
                            id="lngSecondCodeShiteiMethod_<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                            value="<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>"
                            onclick="asChangeSecondCodeShiteiMethod()" onKeyUp="asOnEnter(this);"
                            />範囲指定
                    </label>
                </div>
            </TD>
		</TR>
		<TR>
			<TD NOWRAP WIDTH=70px bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white><%=agstrBrcNm%></FONT></TD>
			<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
				＊<INPUT type="text" name="txtBrcKana" id="txtBrcKana" class="txtNameHead" 
                    onKeyDown="asOnEnter_KeyDown(this)" onKeyUp="asOnEnter(this);" maxlength="50" style="text-align: left;ime-mode: active;width: 330px;">＊
			</TD>
		</TR>		
		<%end select%>
		<%select case Request.QueryString("hidPhase") '企業のときは、店舗区分検索機能表示　Rev 9.9.9 by ooba%>
		<%case CON_HONBU%>
		<TR>
			<TD NOWRAP WIDTH=70px HEIGHT="28px" bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white>店舗区分</FONT></TD>
			<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> >
                
                <label for="rdoTenpoKbn1">
				    <INPUT type="radio" name="rdoTenpoKbn" id="rdoTenpoKbn1" value="1" onKeyUp="asOnEnter(this);"checked/>本部
				</label>           
                <label for="rdoTenpoKbn0">                    
                    <INPUT type="radio" name="rdoTenpoKbn" id="rdoTenpoKbn0" value="0" onKeyUp="asOnEnter(this);">店舗
				</label>           
                <label for="rdoTenpoKbn2">
				    <INPUT type="radio" name="rdoTenpoKbn" id="rdoTenpoKbn2" value="2" onKeyUp="asOnEnter(this);">配送
				</label>           
                <label for="rdoTenpoKbn9">
				    <INPUT type="radio" name="rdoTenpoKbn" id="rdoTenpoKbn9" value="9" onKeyUp="asOnEnter(this);">全て
				</label>           
			</TD>
		</TR>		
		<%end select%>		
	</TABLE>
    <br>
    <table width="450px" align="center">
    <tr>
	    <td align="left">
	    <INPUT type="button" value="クリア" style="HEIGHT: 25px; WIDTH: 70px" id=btnClear name=btnClear
		    onclick="frmSearch.reset();asChangeFirstCodeShiteiMethod();asChangeSecondCodeShiteiMethod();">
	    </td>
	    <td align="right">
	    <INPUT type="button" value="検索" style="HEIGHT: 25px; WIDTH: 70px"
		    onclick="asSearch()" id=btnSerch name=btnSerch>
	    </td>
    </tr>
    </table>
    <iframe name="iFrameAutoCompleteRegist" style="display:none;"></iframe>
	</FORM>
<%
End Sub
%>

<%
Sub asEditResultHTML()
'************************************************************************
'*  関数名　　: Sub asEditResultHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/16 Ver 001 版数を001とする  by 山村
'*          　: 2009/04/06 Rev 9.4.6  メーカー対応  by 土井
'*          　: 2009/09/09 Rev 9.9.9  店舗検索、店舗区分、営業所検索機能追加  by 大庭
'*          　: 2017/02/20 Rev 17.2.20 管理者画面の企業・仕入先・メーカー検索画面のレスポンス改善  by 酒匂
'************************************************************************
	'HTML作成
	if Request.QueryString("hidPhase") = CON_HONBU then		'企業選択
		
		apstrJouiTitle = "企業選択"
		apstrKaiTitle = "店舗選択"

%>		
		<SCRIPT Language="JavaScript">
		<!--
    //選択行のセット
    function asSetData(){
        var apvalTenpo;
        //------- ↓add-sta↓ 2010/01/29 By 鈴木 
        if (frmSearchResult.selBrcCD.selectedIndex == -1) {
            frmSearchResult.selBrcCD[0].selected = true;
        }
        //------- ↑add-end↑ 2010/01/29 By 鈴木
        //企業コード
        parent.opener.document.frmKigyo.hidKigyoCD.value=frmSearchResult.selComCD.value;
        //企業名称
        parent.opener.document.frmKigyo.hidKigyoName.value=frmSearchResult.selComCD[frmSearchResult.selComCD.selectedIndex].text;
        //店舗コード変数セット
        if (frmSearchResult.selBrcCD.value=='NOSELECT'){
            apvalTenpo="000000";}
        else{
            apvalTenpo=frmSearchResult.selBrcCD.value;}
        //店舗名称
        frmSearchResult.hidComName.value=frmSearchResult.selComCD[frmSearchResult.selComCD.selectedIndex].text;
        //店舗コード
        parent.opener.document.frmKigyo.hidTenpoCD.value=Number(apvalTenpo.substr(1,4));
        //店舗名称
        if (frmSearchResult.selBrcCD.value=='NOSELECT'){
            parent.opener.document.frmKigyo.hidTenpoName.value=frmSearchResult.selBrcCD[frmSearchResult.selBrcCD.selectedIndex].text;
            frmSearchResult.hidBrcName.value=frmSearchResult.selBrcCD[frmSearchResult.selBrcCD.selectedIndex].text;
        }else{            
            parent.opener.document.frmKigyo.hidTenpoName.value=frmSearchResult.selBrcCD[frmSearchResult.selBrcCD.selectedIndex].text.substr(7);
            frmSearchResult.hidBrcName.value=frmSearchResult.selBrcCD[frmSearchResult.selBrcCD.selectedIndex].text.substr(7);
        }
        //店舗区分
        if (Number(frmSearchResult.selBrcCD.value.substr(0,1))==1){
            parent.opener.document.frmKigyo.hidTenpoKbn.value=<%=CON_HONBU%>;}
        else{
            parent.opener.document.frmKigyo.hidTenpoKbn.value=<%=CON_TENPO%>;}
        //仕入先情報リセット
        parent.opener.document.frmShiiresaki.hidShiireCD.value=""
        parent.opener.document.frmShiiresaki.hidShiireName.value=""
        parent.opener.document.frmShiiresaki.hidEigyoCD.value=""
        parent.opener.document.frmShiiresaki.hidEigyoName.value=""
        //メーカー情報リセット	Rev 9.4.6
        parent.opener.document.frmMaker.hidMakerCD.value=""
        parent.opener.document.frmMaker.hidMakerName.value=""
        parent.opener.asNameSet();
        frmSearchResult.submit();
    }
			
    //-->
		</script>
<%
		'検索結果データ表示
		call asKekkaTbl()		'Rev 9.4.6 ここに移動


	elseif Request.QueryString("hidPhase") = CON_SIIRE then		'仕入先選択
		apstrJouiTitle = "仕入先選択"
		apstrKaiTitle = "営業所選択"
	
%>
	<SCRIPT Language="JavaScript">
	<!--
    //選択行のセット
    function asSetData()
    {
        var apvalEigyo;
        //------- ↓add-sta↓ 2010/01/29 By 鈴木 
        if (frmSearchResult.selBrcCD.selectedIndex == -1) {
            frmSearchResult.selBrcCD[0].selected = true;
        }
        //------- ↑add-end↑ 2010/01/29 By 鈴木
        //仕入先コード
        parent.opener.document.frmShiiresaki.hidShiireCD.value=frmSearchResult.selComCD.value;
        //仕入先名称
        parent.opener.document.frmShiiresaki.hidShiireName.value=frmSearchResult.selComCD[frmSearchResult.selComCD.selectedIndex].text;
        frmSearchResult.hidComName.value=frmSearchResult.selComCD[frmSearchResult.selComCD.selectedIndex].text;
        //営業所変数セット
        if (frmSearchResult.selBrcCD.value=='NOSELECT') {
            apvalEigyo="0";
        }
        else{
            apvalEigyo=frmSearchResult.selBrcCD.value;
        }
        //営業所コード
        parent.opener.document.frmShiiresaki.hidEigyoCD.value=apvalEigyo;
        //営業所名称
        if (frmSearchResult.selBrcCD.value=='NOSELECT'){
            parent.opener.document.frmShiiresaki.hidEigyoName.value=frmSearchResult.selBrcCD[frmSearchResult.selBrcCD.selectedIndex].text;
            frmSearchResult.hidBrcName.value=frmSearchResult.selBrcCD[frmSearchResult.selBrcCD.selectedIndex].text;
        }else{            
            parent.opener.document.frmShiiresaki.hidEigyoName.value=frmSearchResult.selBrcCD[frmSearchResult.selBrcCD.selectedIndex].text.substr(6);
            frmSearchResult.hidBrcName.value=frmSearchResult.selBrcCD[frmSearchResult.selBrcCD.selectedIndex].text.substr(6);
        }

        //企業情報リセット
        parent.opener.document.frmKigyo.hidTenpoKbn.value=""
        parent.opener.document.frmKigyo.hidKigyoCD.value=""
        parent.opener.document.frmKigyo.hidKigyoName.value=""
        parent.opener.document.frmKigyo.hidTenpoCD.value=""
        parent.opener.document.frmKigyo.hidTenpoName.value=""
        //メーカー情報リセット	Rev 9.4.6
        parent.opener.document.frmMaker.hidMakerCD.value=""
        parent.opener.document.frmMaker.hidMakerName.value=""
        parent.opener.asNameSet();
        frmSearchResult.submit();
    }
    //-->
	</script>
<%
		'検索結果データ表示
		call asKekkaTbl()		'Rev 9.4.6 ここに移動

  'ADD Rev 9.4.6 メーカー対応 by doi
	elseif Request.QueryString("hidPhase") = CON_MAKERKBN then	'メーカー選択
		apstrJouiTitle = "メ│カ│選択"

%>
	<SCRIPT Language="JavaScript">
	<!--
    //選択行のセット
    function asSetData()
    {
        var apvalEigyo;

        //メーカーコード
        parent.opener.document.frmMaker.hidMakerCD.value=frmSearchResult.selComCD.value;
        //メーカー名称
        parent.opener.document.frmMaker.hidMakerName.value=frmSearchResult.selComCD[frmSearchResult.selComCD.selectedIndex].text;
        frmSearchResult.hidComName.value=frmSearchResult.selComCD[frmSearchResult.selComCD.selectedIndex].text;
        //企業情報リセット
        parent.opener.document.frmKigyo.hidTenpoKbn.value=""
        parent.opener.document.frmKigyo.hidKigyoCD.value=""
        parent.opener.document.frmKigyo.hidKigyoName.value=""
        parent.opener.document.frmKigyo.hidTenpoCD.value=""
        parent.opener.document.frmKigyo.hidTenpoName.value=""
        //仕入先情報リセット
        parent.opener.document.frmShiiresaki.hidShiireCD.value=""
        parent.opener.document.frmShiiresaki.hidShiireName.value=""
        parent.opener.document.frmShiiresaki.hidEigyoCD.value=""
        parent.opener.document.frmShiiresaki.hidEigyoName.value=""
        parent.opener.asNameSet();
        frmSearchResult.submit();
    }
    //-->
	</script>
<%
		'検索結果データ表示
		call asKekkaTbl2()

	end if

end sub
%>

<%
Sub asKekkaTbl()
'************************************************************************
'*  関数名　　: Sub KekkaTbl() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2001/04/16 Ver 001 版数を001とする  by 山村
'*　　　　　　: 2011/02/07 Rev 11.2.7 iPad/iPhone対応　by 神田
'*          　: 2017/02/20 Rev 17.2.20 管理者画面の企業・仕入先・メーカー検索画面のレスポンス改善  by 酒匂
'************************************************************************

%>
    <BODY>
	<table WIDTH="450px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
	<form name="frmSearchResult" method="post" action="SessionSet.asp" target="_parent">
	<TR ALIGN="center">
		<td width="20px" valign=center align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white><%=apstrJouiTitle%></FONT></td> 
		<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> height=15px >
		<select name="selComCD" size="10" style="width:100%"  id="selComCD">
    	</select>
        <input name="hidComName" type="hidden" value="">
        
	    <input type="hidden" id="selComCD_FlagNoSelect"  value="0">
	    <input type="hidden" id="selComCD_hidPhase"      value="<%=Request.QueryString("hidPhase") %>">
		</td></tr>
	<TR ALIGN="center">
		<td width="20px" valign=center align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white><%=apstrKaiTitle%></FONT></td> 
		<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> height=15px>
		<%If Cstr(Trim(Session("LogonDevice"))) = G_CON_IPAD Or Cstr(Trim(Session("LogonDevice"))) = G_CON_IPHONE Then%>
		<!--iPad/iPhoneの場合はonchange-->
			<select name="selBrcCD" id="selBrcCD" size="10" style="width:100%" onchange="asSetData();"></select>
		<%Else%>
			<select name="selBrcCD" id="selBrcCD" size="10" style="width:100%" onclick="asSetData();"></select>
		<%End If%>
            
	    <input type="hidden" id="selBrcCD_FlagNoSelect"       value="1">
	    <input type="hidden" id="selBrcCD_idFirstSelect"      value="selComCD">
	    <input type="hidden" id="selBrcCD_hidPhase"      value="<%=Request.QueryString("hidPhase") %>">
		<input name="hidBrcName" type="hidden">
<%	if apstrJouiTitle = "仕入先選択" then	%>
		<input name="hidKbn" type="hidden" value="2">
<%	end if	%>		
                       
</td></tr></form>
	</TABLE>
	<%
end sub
%>

<%
Sub asKekkaTbl2()
'************************************************************************
'*  関数名　　: Sub KekkaTbl2() 
'*  版数　　　: 001
'*  機能概要　: 検索結果のテーブルHTML文作成(メーカー用)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2009/04/06 Rev 9.4.6  メーカー対応  by 土井
'*          　: 2017/02/20 Rev 17.2.20 管理者画面の企業・仕入先・メーカー検索画面のレスポンス改善  by 酒匂
'************************************************************************
  
	%>
    <BODY>
	<table WIDTH="450px" ALIGN="center" BORDER="1" CELLSPACING="1" CELLPADDING="2" bordercolor=<% = SUBWIN_TABLE_BORDERCOLOR %> 
	bordercolordark=<% = SUBWIN_TABLE_BORDERCOLORDARK %> bordercolorlight=<% = SUBWIN_TABLE_BORDERCOLORLIGHT %>>
	<form name="frmSearchResult" method="post" action="SessionSet.asp" target="_parent">
	<TR ALIGN="center">
		<td width="20px" valign=center align=center bgcolor=<% = SUBWIN_TABLE_TITLE %>><FONT color=white><%=apstrJouiTitle%></FONT></td> 
		<TD NOWRAP bgcolor=<% = SUBWIN_TABLE_FIELD %> height=15px >
		<%If Cstr(Trim(Session("LogonDevice"))) = G_CON_IPAD Or Cstr(Trim(Session("LogonDevice"))) = G_CON_IPHONE Then%>
		<!--iPad/iPhoneの場合はonchange-->
			<select name="selComCD" id="selComCD" size="20" style="width:100%" onchange="asSetData();">
		<%Else%>
			<select name="selComCD" id="selComCD" size="20" style="width:100%" onclick="asSetData();">
		<%End If%>
    		</select>
        <input name="hidComName" type="hidden">
        
	    <input type="hidden" id="selComCD_FlagNoSelect"  value="0">
	    <input type="hidden" id="selComCD_hidPhase"      value="<%=Request.QueryString("hidPhase") %>">        
        </td></tr>
		<input name="hidKbn" type="hidden" value="6">
		<input name="selBrcCD" type="hidden" value="0">
		<input name="hidBrcName" type="hidden">
        
	</form>
	</TABLE>

	<%
end sub
%>

<%
Sub asCreateJavascriptHtml()
'************************************************************************
'*  関数名　　: Sub asCreateJavascriptHtml() 
'*  版数　　　: 001
'*  機能概要　: Javascriptの読み込み
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2017/02/20 Rev 17.2.20 管理者画面の企業・仕入先・メーカー検索画面のレスポンス改善  by 酒匂
'*          　: Rev 17.4.4 オートコンプリート対応 by tamura
'************************************************************************
	'--------------------------------------------------
	' 全機能共通JS
	'--------------------------------------------------
	Call csIncludeCommonJavascriptHtmlHeader()

%>
<script type="text/javascript">
<!--
    history.forward();

    $(function () {

        // Ajaxエンコーディング用Javascriptの読み込み
        var script_tag = document.createElement("script");
        script_tag.type = "text/javascript";
        script_tag.src = "../../../food/common_t/js_ajax_escape.js";
        $("body").append(script_tag);

        //引き継ぎ値の表示と検索実行
        $("#txtFrom").val('<%=request("txtFrom")%>')
        $("#txtTo").val('<%=request("txtTo")%>')
        if ($("#txtFrom").val() != ""){
            $("#rdoTenpoKbn9").prop("checked",true);
            asSearch()
        }
    });

    //コード・指定方法の変更時処理（上位ｺｰﾄﾞ）
    function asChangeFirstCodeShiteiMethod() {

        var xFirstCodeShiteiMethod = $("#idFirstCodeShiteiMethod input[name=lngFirstCodeShiteiMethod]:checked").val();
        switch (xFirstCodeShiteiMethod) {
            case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
                //値指定
                $("#idCodeTextTo").hide();
                break;
            case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
                //範囲指定
                $("#idCodeTextTo").show();
                break;
        }
    }

    //コード・指定方法の変更時処理（下位ｺｰﾄﾞ）
    function asChangeSecondCodeShiteiMethod() {

        var xSecondCodeShiteiMethod = $("#idSecondCodeShiteiMethod input[name=lngSecondCodeShiteiMethod]:checked").val();
        switch (xSecondCodeShiteiMethod) {
            case "<% cwStr(G_CON_SHITEI_METHOD_VALUE) %>":
                //値指定
                $("#idSecondCodeTextTo").hide();
                break;
            case "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>":
                //範囲指定
                $("#idSecondCodeTextTo").show();
                break;
        }
    }

    //検索実行処理
    function asSearch() {
        if (afValidateInput()) { 
            $("#idAjaxWaitGif").show();
            asSearch_Meisai();
        }
    }
    
    //Enterキー押下時の処理
    var xKeyCode = 0
    function asOnEnter_KeyDown(vObj) {
        xKeyCode = window.event.keyCode
    }
    function asOnEnter(vObj) {
        if (window.event.keyCode == 13 && window.event.keyCode == xKeyCode) {
            asSearch()
            xKeyCode = 0
        } else {
            if (window.event.keyCode == 13 && xKeyCode == 0) {
                asSearch()
                xKeyCode = 0
            }
        }
    }
        
    //入力チェック
    function afValidateInput(){
    
        var $xObj;
        var $xObj2;
        var xMethod;

        <%'上位コード：コードチェック・半角文字数チェック(8)・大小比較チェック '%>
        xMethod = $("#idFirstCodeShiteiMethod input[name=lngFirstCodeShiteiMethod]:checked").val();
        $xObj = $("#txtFrom");
        $xObj2 = $("#txtTo");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateIsCode_jQueryObj($xObj)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, 8)) {
            return false;
        }
        if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
            cfValidateSQL_jQueryObj($xObj2);
            if (!cfValidateIsCode_jQueryObj($xObj2)) {
                return false;
            }
            if (!cfValidateHankakuLength_jQueryObj($xObj2, 8)) {
                return false;
            }
            if ($xObj.val() != "" && $xObj2.val() != "") {
                if ($xObj.val() - 0 > $xObj2.val() - 0) {
                    alert("コードの範囲指定が誤っています");
                    $xObj.focus();
                    return false;
                }
            }
        } else {
            $xObj2.val("");
        }
        <%'上位名称：禁則チェック・全角文字数チェック(50) '%>
        $xObj = $("#txtKana");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            return false;
        }

        <% if Request.QueryString("hidPhase") <> CON_MAKERKBN Then%>	        
        <%'下位コード：コードチェック・半角文字数チェック(3 or 4)・大小比較チェック '%>
        xMethod = $("#idSecondCodeShiteiMethod input[name=lngSecondCodeShiteiMethod]:checked").val();
        $xObj = $("#txtBrcFrom");
        $xObj2 = $("#txtBrcTo");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateIsCode_jQueryObj($xObj)) {
            return false;
        }
        if (!cfValidateHankakuLength_jQueryObj($xObj, <% cwStr(agstrBrcMaxLength) %>)) {
            return false;
        }
        if (xMethod == "<% cwStr(G_CON_SHITEI_METHOD_RANGE) %>") {
            cfValidateSQL_jQueryObj($xObj2);
            if (!cfValidateIsCode_jQueryObj($xObj2)) {
                return false;
            }
            if (!cfValidateHankakuLength_jQueryObj($xObj2, <% cwStr(agstrBrcMaxLength) %>)) {
                return false;
            }
            if ($xObj.val() != "" && $xObj2.val() != "") {
                if ($xObj.val() - 0 > $xObj2.val() - 0) {
                    alert("コードの範囲指定が誤っています");
                    $xObj.focus();
                    return false;
                }
            }
        } else {
            $xObj2.val("");
        }
        <%'下位名称：禁則チェック・全角文字数チェック(50) '%>
        $xObj = $("#txtBrcKana");
        cfValidateSQL_jQueryObj($xObj);
        if (!cfValidateZenkakuLength_jQueryObj($xObj, 50)) {
            return false;
        }
        <% End If%>	
        return true;
    }

    
    //検索実行
    function asSearch_Meisai() {
        <%' ボタン・セレクト非活性化 '%>
        asDisabled(true);
        <%' 明細Div・コメントDivを非表示 '%>
        $("#divMeisai").hide();
        $("#idCommonMessageBlock").hide();
        <%'パラメータ取得 '%>
        var xstrFirstName = $("#txtKana").val();
        if (xstrFirstName) {
            xstrFirstName = afAjaxSearch_EscapeSJIS(xstrFirstName);
        }
        var xstrSecondName = $("#txtBrcKana").val();
        if (xstrSecondName) {
            xstrSecondName = afAjaxSearch_EscapeSJIS(xstrSecondName);
        }
        <%'企業・仕入先リストクリア(時間短縮)%>
        $("#selComCD")[0].innerHTML = '';
        <%'オートコンプリート登録%>
        document.getElementById("frmSearch").submit();        

        var xDataMap = 
         { 
           strhidPhase               : $("#selComCD_hidPhase").val()
         , strFirstCode_From         : $("#txtFrom").val()
         , strFirstCode_To           : $("#txtTo").val()
         , strFirstCode_Joken        : $("#frmSearch input[name=lngFirstCodeShiteiMethod]:checked").val()
         , strFirstName              : xstrFirstName
         , strSecondCode_From        : $("#txtBrcFrom").val()
         , strSecondCode_To          : $("#txtBrcTo").val()
         , strSecondCode_Joken       : $("#frmSearch input[name=lngSecondCodeShiteiMethod]:checked").val() 
         , strSecondName             : xstrSecondName
         , strTenpoKbn               : $("#frmSearch input[name=rdoTenpoKbn]:checked").val() 
         , blnDebugMode				 : "<% = agblnDebugMode %>"
         , intDefaultDBConnection    : "<% = agintDefaultDBConnection %>"
         };
        <%' Ajax実行 '%>
        csAspitAjaxJSON({
             name       : "asSearch_Meisai"
            ,url        : "../aspselect/kensakuAjax_meisai.asp"
            ,data       : xDataMap
            ,procid     : "<% cwStr(SESSION("PROCID")) %>"
            ,success    : function(json, textStatus, jqXHR) { // 正常系処理
                if (json.strResultMessage == ""){
                    afLoadSelect_selComCD()
                    $("#divMeisai").show();
                }else{
                    asShowMessage(json.strResultMessage);
                    <%' ボタン・セレクト活性化 '%>
                    asDisabled(false)
                }
                
            }
            ,error      : function(jqXHR, textStatus, errorThrown) { // Ajaxエラー時処理
                <%' ajaxエラー '%>
                asShowMessage("<% Response.Write afGetMessage(G_CON_RESULT_CODE_NG) %>");
                <%If agblnDebugMode Then%>
                <%'エラー内容を明細部に表示 '%>
                $("#divMeisai").html(jqXHR.responseText);
                <%End If%>
                }
            ,complete   : function(jqXHR, textStatus) { // 共通後処理
                afAjaxWaitHide();
            }
        });
    }

    //メッセージ表示
    function asShowMessage(vMessage) {
        $("#spanJyokenMessage").html(vMessage);
        $("#idCommonMessageBlock").show();
        afAjaxWaitHide();
    }

    //待機画像非表示
    function afAjaxWaitHide() {
        $("#idAjaxWaitGif").hide();
    }
    //ボタン・セレクトの活性化、非活性化制御
    function asDisabled(vBln) {
        $("#btnSerch").prop("disabled", vBln);
        $("#btnClear").prop("disabled", vBln);
        $("#selComCD").prop("disabled", vBln);
        $("#selBrcCD").prop("disabled", vBln);
    }
    //-->
</script>
<%
    If Request.QueryString("hidPhase") = CON_MAKERKBN Then
        '上位セレクトボックスを利用  
        Call asIncludeFirstSelectHeader("selComCD", agblnDebugMode)
    Else
        '上位セレクトボックスを利用  
        Call asIncludeFirstSelectHeader("selComCD", agblnDebugMode)
        '下位セレクトボックスを利用
        Call asIncludeSecondSelectHeader("selBrcCD", agblnDebugMode)
    End If

End Sub
%>

<%
Function afGetMessage(ByVal vErrorCode)
'************************************************************************
'*  関数名      : Function afGetMessage
'*  機能概要    : エラーメッセージを取得
'*  引数        : ByVal vErrorCode : エラーコード(IN)
'*  戻り値      : エラーメッセージ
'*  備考        :
'*  更新履歴　　: 2017/02/20 Rev 17.2.20 管理者画面の企業・仕入先・メーカー検索画面のレスポンス改善  by 酒匂
'************************************************************************
    Dim xMessage
    
    Select Case vErrorCode
    Case G_CON_RESULT_CODE_SUCCESSFUL
        xMessage = ""
    Case G_CON_RESULT_CODE_NO_DATA
        '"検索データはありませんでした。"
        xMessage = MSG_INF007
    Case G_CON_RESULT_CODE_NG_RETRY_POSSIBLE
        '"現在アクセスが集中しているか、処理に時間がかかっている可能性があります。<br>大変申し訳ありませんが、 しばらく時間をあけてから再度実行してください。<br>※検索条件がある場合は項目を絞り込んでから再度実行してください。"
        xMessage = MSG_ERR001
    Case Else
        '"内部的なエラーが発生しているため<br>データベースサーバーに接続できません。<br>大変申し訳ありませんが、しばらく時間をあけて頂くか<br>ヘルプデスク（0120-453-016）までご連絡ください。"
        xMessage = MSG_ERR057
    End Select
    
    afGetMessage = xMessage
    
End Function
%>
