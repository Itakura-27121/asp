<!-- Revision 22.4.18 -->
<%
'************************************************************************
'*  ファイル名  : entry_common.asp
'*  機能概要    : 単価設定画面を表示
'*  備考        : 
'*  更新履歴    : 2010/06/01 Rev 10.6.1 新規作成 by宮本
'*              : Rev 21.12.9  No.247 ASPIT発注買掛・勤怠・シフト機能のマルチブラウザ対応（優先度：高）（s-1114）・No21 by 吉村
'*              : Rev 22.4.18  No.224 在庫棚卸管理システムにおける本部単価関連項目の表示改修（s-1098）by 横尾
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE
'************************************************************************
%>
<!--#INCLUDE FILE="../../../common/include.asp"-->
<!--#INCLUDE FILE="../../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../../common_t/vbs_order.asp"-->
<!--#INCLUDE FILE="../../../common_t/vbs_vbscript.asp"-->
<!--#INCLUDE FILE="../../../common_t/vbs_const.asp"-->
<!--#INCLUDE FILE="../../common/vbs_vbscript_furikae.asp"-->

<HTML>
<HEAD>
<META HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<META NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<TITLE>単価設定</TITLE>
<LINK rel="StyleSheet" type="text/css" href="../<% = SUBWIN_STYLESHEET %>">

<SCRIPT Language="JavaScript">
<!--

-->
</SCRIPT>
</HEAD>

<%
	
	Dim agvalTblData()		'検索結果データ
	Dim agintTotalData		'検索データ総数
	Dim agstrKaishibi		'単価取得条件・引数(仕入先開始日)
	Dim agstrTenpoCd		'単価取得条件・引数(店舗ｺｰﾄﾞ)
	Dim agstrTaisyoYM		'単価取得条件・引数(対象年月)
	Dim agstrSyokuzaiCd		'単価取得条件・引数(企業食材CD)
	Dim agstrRowCnt			'単価取得条件・引数(カウント)
	Dim agstrTanka			'単価取得条件・引数(単価)
	
	Dim agintTenpoKbn       '店舗区分
	Dim xObjArgument

	'メイン
	call asMain

Sub asMain()
	'セッションチェック
	if not cfSessionChk then exit sub
	
	'単価データ取得
	if (afEditTable=false) then
		exit sub
	end if
		
	'HTML作成
	call asEditHTML()
	
end sub
%>

<%
Sub asEditHTML()
'************************************************************************
'*  関数名　　: Sub asEditHTML() 
'*  版数　　　: 001
'*  機能概要　: 単価データ表示HTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/06/01 Rev 10.6.1 新規作成  by 宮本
'************************************************************************
	dim xFurikaeTanka
	
	if SESSION("PROCID") = "TGF310" then
		'食材振替一括入力より遷移時は、引数で渡した振替単価を表示
		xFurikaeTanka = FormatNumber(agstrTanka,2)
	else
		'食材振替入力より遷移時は、SQLで取得した振替単価を表示
		xFurikaeTanka = FormatNumber(agvalTblData(5,0),2)
	end if
	
	'HTML文作成
	%>
	<BODY bgcolor="papayawhip">

	<FORM name="frmTanaka" target="fraBody">
	<table WIDTH="200px" height=20px  BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=<% = GG_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = GG_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = GG_TABLE_BORDERCOLORLIGHT %>  align="center">
	</TABLE>
			
	<table WIDTH="200px" height=20px BORDER="1" CELLSPACING="1" CELLPADDING="2" 
		bordercolor=<% = GG_TABLE_BORDERCOLOR %> 
		bordercolordark=<% = GG_TABLE_BORDERCOLORDARK %> 
		bordercolorlight=<% = GG_TABLE_BORDERCOLORLIGHT %> align="center">
		<tr>
			<td NOWRAP WIDTH="20px" bgcolor=<% = GG_TABLE_FIELD %> >
				<input type="radio" value="0" name="rdoTanka" onclick="hidTanka.value=0" >
			</td>
			<td NOWRAP bgcolor=<% = GG_TABLE_TITLE %> >
				<font color="white">振替単価</font>
			</td>
			<td NOWRAP bgcolor=<% = GG_TABLE_FIELD %> >
				<% = xFurikaeTanka %></a></TD>
			</td>
			<input type="hidden" name="hidFurikaeTanka" value=<% = FormatNumber(agvalTblData(3,0),2) %>>
		</tr>
		<tr>
			<td NOWRAP WIDTH="20px" bgcolor=<% = GG_TABLE_FIELD %> >
				<input type="radio" value="1" name="rdoTanka" onclick="hidTanka.value=1" >
			</td>
			<td NOWRAP bgcolor=<% = GG_TABLE_TITLE %> >
				<font color="white">マスタ単価</font>
			</td>
			<td NOWRAP bgcolor=<% = GG_TABLE_FIELD %> >
				<% = FormatNumber(agvalTblData(3,0),2) %></a></TD>
			</td>
		</tr>
		<tr>
			<td NOWRAP WIDTH="20px" bgcolor=<% = GG_TABLE_FIELD %> >
				<input type="radio" value="2" name="rdoTanka" onclick="hidTanka.value=2" >
			</td>
			<td NOWRAP bgcolor=<% = GG_TABLE_TITLE %> >
				<font color="white">入力単価</font>
			</td>
			<td NOWRAP bgcolor=<% = GG_TABLE_FIELD %> >
				<input name="txtInputTanka" style="text-align:right" style="WIDTH:100%" maxlength="10" onKeyPress="return asSubmitStop(event);">
			</td>
		</tr>
		<input type="hidden" name="hidTanka" value="0">
	</TABLE>
	<table width="100%">
		<tr>
			<td align="left">
			<INPUT type="button" value="反映" style="HEIGHT: 25px; WIDTH: 70px"
				onclick="if(asTanka()==true){fncSetValue('<%= agvalTblData(0,0) %>','<%= agvalTblData(1,0) %>','<%= agvalTblData(2,0) %>','<%= agvalTblData(3,0) %>','<%= agvalTblData(4,0) %>','<%= xFurikaeTanka %>','<%= agvalTblData(6,0) %>');};" id=button1 name=btnReflect>
			</td>
			<td align="right">
			<INPUT type=button value=閉じる name=btnClose style="HEIGHT: 25px; WIDTH: 70px"
				onclick="parent.close()">
			</td>
		</tr>
	</table>
	</FORM>
	</BODY>
	</HTML>
<%
end sub
%>

<%
Sub asNullHTML()
'************************************************************************
'*  関数名　　: Sub asNullHTML() 
'*  版数　　　: 001
'*  機能概要　: 検索データ無し時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/06/01 Rev 10.6.1 新規作成
'************************************************************************

	'HTML作成
	%>
	<BODY>
	<CENTER>
	<STRONG><FONT color=red>検索データはありませんでした</FONT></STRONG>
	<P>
	</CENTER>
	</BODY>
	</HTML>
	<%
end sub
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: asErrorHTML 
'*  版数　　　: 001
'*  機能概要　: Dbエラー時のHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/06/01 Rev 10.6.1 新規作成
'************************************************************************

	'HTML作成
	%>
	<body>
	<center>
	<strong><font color="red">処理がタイムアウトになりました<br>時間をおいて再度実行してください</font></strong>
	</center>
	</body>
	</html>
	<%
end sub
%>

<%
function afGetHiduke()
'************************************************************************
'*  関数名　　: function afGetHiduke() 
'*  版数　　　: 001
'*  機能概要　: 決算日取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/06/01 Rev 10.6.1 新規作成
'************************************************************************
	Dim apstrSql				'SQL文字列
	Dim apintKensu				'件数
	Dim apstrData()				'決算ﾃﾞｰﾀ
	Dim apstrKessanD			'決算日
	Dim apstrKessanM			'決算月
	Dim apintNendoFlg			'年度ﾌﾗｸﾞ
	Dim apintGetudoFlg			'月度ﾌﾗｸﾞ
	
	'決算月・決算日を抽出
	apstrSql = " SELECT 決算月,決算日,年度ﾌﾗｸﾞ,月度ﾌﾗｸﾞ FROM M_企業" & _
			   " WHERE 企業CD=" & Session("wk_ComCD")

	Select Case cfMkArraySearchData(apstrSql,apintKensu,apstrData,true)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		call csOutputLogTxt(Err.Number,"afGetHiduke(entry_common.asp):" & Err.Description, "【SQL】" & apstrSql, " tanka")
		call asErrorHTML()
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asNullHTML()
		exit function
	end select
		
	apstrKessanD = right("00" & apstrData(1,0),2)	'決算日
	apstrKessanM = right("00" & apstrData(0,0),2)	'決算月
	apintNendoFlg = apstrData(2,0)					'年度ﾌﾗｸﾞ
	apintGetudoFlg = apstrData(3,0)					'月度ﾌﾗｸﾞ
	
	'対象月度を求める
	call csGetGetudo(agstrKaishibi,apstrKessanD,apintGetudoFlg,agstrTaisyoYM)
	
	afGetHiduke = true

End function
%>

<%
function afGetTenpoKbn()
'************************************************************************
'*  関数名　　: function afGetTenpoKbn() 
'*  版数　　　: 001
'*  機能概要　: 店舗区分取得
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2014/02/21 Rev 10.6.1 新規作成
'************************************************************************
	Dim xstrSql				'SQL文字列
	
	afGetTenpoKbn = false
	
	'店舗区分を抽出
	xstrSql = " SELECT 店舗区分 FROM M_店舗" & _
			  " WHERE 企業CD=" & Session("wk_ComCD") & _
			  "   AND 店舗CD=" & agstrTenpoCd

	Select Case cfGetSearchData(xstrSql,agintTenpoKbn,true)
	case SQL_SUCCESS
	case SQL_NG
	'エラー
		call csOutputLogTxt(Err.Number,"afGetTenpoKbn(entry_common.asp):" & Err.Description, "【SQL】" & xstrSql, " tanka")
		call asErrorHTML()
		exit function
	case SQL_DATA_NONE
	'検索データ無し
		call asNullHTML()
		exit function
	end select
		
	afGetTenpoKbn = true

End function
%>


<script language="JavaScript">
<!--

//入力単価チェック
function asTanka()
{

	//必須チェック
    if (afIsRadioChk()==false){
        return false;
    }
	
    //数値チェック
    if (afIsNumeric(frmTanaka.txtInputTanka,7,2,false)==false){
        return false;
    }
	
    return true;
}

//反映ボタン押下時、呼出関数
function fncSetValue(apstrSyokuzaiCd,apstrSyokuzaiNm,apstrTaniNm,apstrMstTanka,apstrMstTanka_Hnb,apstrTanka,apstrTanka_Hnb)
{
	//設定された単価をセットする
	if (frmTanaka.hidTanka.value == 1){
		//マスタ単価
		apstrTanka = apstrMstTanka
		apstrTanka_Hnb = apstrMstTanka_Hnb
	}else if (frmTanaka.hidTanka.value == 2){
		//入力単価
		apstrTanka = frmTanaka.txtInputTanka.value
	}
	
	//単価変更関数を呼び出す：tgf030/meisai.asp
	//引数：変更対象データ行、店舗単価、本部単価
	parent.opener.parent.fraMeisai.asChgFurikaeTanka(<%=agstrRowCnt%>,apstrTanka,apstrTanka_Hnb);
	
	window.close();
}

//必須チェック
function afIsRadioChk()
{
	var idx;
	var chkFlg;

	chkFlg = 0;

	//必須チェック
	for (idx=0;idx<3;idx++) {
		if (frmTanaka.rdoTanka[idx].checked==true){
			chkFlg = 1;
		}
	}

	if (chkFlg==0){
	    alert("単価を選択してください");
		return false;
	}
	
    return true;
}

//数値チェック
function afIsNumeric(obj,aplngSeisuuKeta,aplngSyousuuKeta,apblnMinusFlg)
{
    var aplngValue;         //チェック値
    var aplngSeisu;         //整数部
    var aplngSyosu;         //小数部
    var apstrFugou;         //符号
    var aplngDotCnt=0;      //ドット数
	
	//入力単価未チェックの場合は以降のチェックは行わない
	if (frmTanaka.hidTanka.value!=2){
	    return true;
	}
	
    //全角→半角
    asToHankaku(obj);

    //オブジェクトより値を取得
    aplngValue = obj.value;

    //数値チェック
    if (aplngValue == "") {
        aplngValue = "0";
    }else{
        //カンマをいったん削除
        aplngValue = obj.value;
        while(aplngValue.search(",") != -1){
            aplngValue = aplngValue.replace(",", "");
        }

        //半角全角スペースを削除
        while(aplngValue.search("[ 　]") != -1){
            aplngValue = aplngValue.replace(" ", "").replace("　", "");
        }

        //先頭に符号があるなら一時退避させる
        if (aplngValue.charAt(0) == "+" || aplngValue.charAt(0) == "-"){
            apstrFugou = aplngValue.charAt(0);
            aplngValue = aplngValue.slice(1,99);
        }

        //先頭が"0"なら取り除く
        while (aplngValue.charAt(0) == "0"){
            aplngValue = aplngValue.slice(1,99)
        }
        if (aplngValue == ""){
            aplngValue = "0";
        }

        //先頭が"."なら0を先頭に加える
        if (aplngValue.charAt(0) == "."){
            aplngValue = "0" + aplngValue;
        }

        //最後が"."なら"."を取り除く
        if (aplngValue.charAt(aplngValue.length) == "."){
            aplngValue = aplngValue.slice(1,eval(aplngValue.length) - 1);
        }

        for (i=0; i<aplngValue.length; i++){
            if ("0123456789.".indexOf(aplngValue.charAt(i),0) < 0){
                alert("正しい数値を入力してください");
                obj.focus();
                obj.select();
                return false;
            }
            if (aplngValue.charAt(i) == "."){
                aplngDotCnt = aplngDotCnt + 1;
            }
            if (aplngDotCnt == 2){
                alert("正しい数値を入力してください");
                obj.focus();
                obj.select();
                return false;
            }
        }

        //整数部桁数チェック
        aplngSeisu = Math.floor(aplngValue)
        if (("" + aplngSeisu).length > aplngSeisuuKeta){
            alert("規定以上の数値を入力しています");
            obj.focus();
            obj.select();
            return false;
        }

        //小数部桁数チェック
        aplngSyosu = eval(aplngValue.length) - eval(("" + aplngSeisu).length) - 1;
        if (aplngSyosu > aplngSyousuuKeta){
            alert("規定以上の数値を入力しています");
            obj.focus();
            obj.select();
            return false;
        }

        //符号の付加
        if (apstrFugou == "-"){
            aplngValue = apstrFugou + aplngValue;
            if (apblnMinusFlg == false){
                alert("マイナス値は入力できません");
                obj.focus();
                obj.select();
                return false;
            }
        }

    }

    //オブジェクトに値をセット
    obj.value = aplngValue;

    return true;

}

//全角から半角へ変換
function asToHankaku(obj)
{
    <% csToHankaku "obj" %>
}

//Enter押下時のsubmitキャンセル関数
function asSubmitStop(e)
{
    if(!e) var e = window.event;
    
    if(e.key === "Enter") {
		return false;
    }    
}

-->
</script>

