<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名  : kensaku.asp
'*  機能概要    : 検索画面を表示
'*  備考        :
'*  更新履歴    : 2002/02/25 Ver 001 版数を001とする  by 宮城
'*              : 2010/05/17 Rev10.5.17 閉店店舗対応、ｼﾞｰ、ｻﾞｰ、SVR対応、SVF化対応 by 宮本
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
%>
<%
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="../../common/putlog.asp"-->
<!--#INCLUDE FILE="../../common/fccommon.asp"-->

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GF_STYLESHEET %>">

<script Language="JavaScript">
<!--
	//ブラウザの戻るボタンを無効化
	history.forward();

//年月チェック(プレビューボタン押下時)
function afNengetuChk()
{
	var xDate;
	var xYW
	//システム月以後はエラー
	
	xDate = document.frmKensaku.hidSyuCD.value;
	xYW = document.frmKensaku.Taisho_Year.value + document.frmKensaku.Taisyo_Syu.value;
	if (eval(xDate)<eval(xYW)) {
		alert("未来日付は指定できません");
		return false;
	}
	return true;
}
//-->
</script>


</head>

<%
'変数宣言
Dim aglngKigyoCd				'所属企業コード
Dim aglngTenpoCd				'所属店舗コード

Dim agvalTblData()				'検索結果データ
Dim agvalTblCnt					'検索結果データ

Dim agintYear()

Dim agintError					'エラー処理コード
Dim agstrSysDate				'システム日付
Dim i							'カウンタ
Dim agstrSql					'SQL文
Dim	agstrSyuCD					'今週CD

Dim agstrKitenbi				'基準日
Dim apstrTenpoData()			'店舗データ配列
Dim aplngTenpoCnt				'店舗データ件数
Dim astrReqSelKigyoTenpoCSV		'店舗データCSV

	call asMain()

%>

<%
Sub asMain
'************************************************************************
'*  関数名　　: Sub asMain() 
'*  版数　　　: 001
'*  機能概要　: メイン処理
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/01 Ver 001 版数を001とする  by 宮城
'************************************************************************
	
	aglngKigyoCd   = Session("wk_ComCD")
	aglngTenpoCd   = Session("wk_BrcCD")

	'システム日付取得(yyyy/mm/dd)
	agstrSysDate=left(cfSetDatetime(),10)
	
	call afGetChangeSyucd
	
	'HTML作成
	call asMakeHTML
	
End Sub
%>

<%
Sub asMakeHTML()
'************************************************************************
'*  関数名      : Sub asMakeHTML() 
'*  機能概要    : HTML文作成
'*  引数        : 無し
'*  備考        :
'*  更新履歴    : 2002/03/01 Ver 001 版数を001とする  by 宮城
'*              : 2010/05/17 Rev10.5.17 閉店店舗対応、ｼﾞｰ、ｻﾞｰ、SVR対応、SVF化対応 by 宮本
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim apintYear_First		'年始め
Dim apintYear_Last		'年終わり
Dim aplngIdx			'ループカウンタ
Dim apintYear
Dim apintMonth
Dim apstrSQL 
Dim apstrTemp()
Dim apintTemp
Dim apintSyuCD
Dim apstrGatudo
Dim apstrNendo
Dim apintSyu
'--------------------------
Dim apintKessanM
Dim apintKessanD
Dim apintGetudoFlg
Dim apintNendoFlg
Dim apstrSyusyoyoubi
Dim apstrSyusyonichi


	apstrSQL = "SELECT 決算日,月度ﾌﾗｸﾞ,決算月,年度ﾌﾗｸﾞ,週初曜日,週初日 FROM M_企業 WHERE 企業CD = " & aglngKigyoCd
	select case cfMkArraySearchData(apstrSQL,apintTemp,apstrTemp,true)
	case SQL_NG
	'エラー
		call csOutputLogTxt(err.number, "asMakeHTML(kensaku.asp):" & err.Description & "【SQL】" & apstrSQL, "Error","gfr100")
		agintError = 99
		call asErrorHTML
		exit sub
	case SQL_DATA_NONE
	'検索データ無し
		agintError = 2
		call asErrorHTML
		exit sub
	end select
		
	apintKessanM = apstrTemp(2,0)
	apintKessanD = apstrTemp(0,0)
	apstrSyusyoyoubi = apstrTemp(4,0)
	apstrSyusyonichi = apstrTemp(5,0)
	apintNendoFlg = apstrTemp(3,0)
	apintGetudoFlg = apstrTemp(1,0)
		
	'決算月日
	apintMonth = right("00" & apintKessanM,2) & "/" & right("00" & apintKessanD,2)
	
	'今週CD取得
	agstrSyuCD = cfGetWeekCd(agstrSysDate,apstrSyusyoyoubi,apstrSyusyonichi,apintMonth,apintNendoFlg,apintGetudoFlg)
	
	'週CD(#9)取得
	apintSyuCD = cstr(right(agstrSyuCD,2))
	
	'年度取得
	apstrNendo = cint(left(agstrSyuCD,4))

	'年始め、終わりセット
	apintYear_First = cint(left(agstrSyuCD,4)) - 4
	apintYear_Last = cint(left(agstrSyuCD,4))
	
	call afSyuKeisan(apintYear_First,apintYear_Last,apstrSyusyonichi,apstrSyusyoyoubi,apintNendoFlg)
	
	'システム年取得
	apintYear = year(now)
	
	'基準日の取得
	Select Case cfGetKijunbi(Session("wk_ComCD"), agstrKitenbi, true)
		Case SQL_NG
			agintError = 99
			Call csOutputLogTxt(err.number, "asMakeHTML(kensaku.asp):基準日取得エラー(" & err.Description & ")", "Error", "gfr100")
			Call asErrorHTML
			Exit Sub
		Case SQL_DATA_NONE
			agintError = 2
			Call asErrorHTML
			Exit Sub
	End Select
	
	'店舗ﾃﾞｰﾀ取得
	if not(afGetTenpoCSV()) then
		call asErrorHTML
		exit sub
	end if

	'店舗ﾃﾞｰﾀチェック
	if not(afGetTenpo()) then
		call asErrorHTML
		exit sub
	end if

%>
<!--HTML本文開始-->
<body onload="onLoadLogic()">
	<form action="crw.asp" method="POST" name="frmKensaku" onsubmit="return false" target="fraMeisai">
	<!--検索条件ヘッダ-->
	<table align="center" height="100%" width="100%">
	<tr>
		<td>
        	<!--検索条件-->
        	<table ALIGN="center" WIDTH="400px" BORDER="1" CELLSPACING="1" CELLPADDING="2"
        	 bordercolor="<% = GF_TABLE_BORDERCOLOR %>" bordercolordark="<% = GF_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GF_TABLE_BORDERCOLORLIGHT %>">
        	<tr>
        		<td WIDTH="60px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
        			<font color="white">対象年度</font>
        		</td>
        		<td noWrap WIDTH="340px" HEIGHT="20px" bgcolor="<% = GF_TABLE_FIELD %>">
        			
        			<select size="1" name="Taisho_Year" style="HEIGHT: 20px; WIDTH: 55px"
        			onchange="cfChkSyuCD(this.value,document.frmKensaku.Taisyo_Syu.value);
        				cfGetChangeSyucd(eval(this.value)-eval(<%=apintNendoFlg%>),document.frmKensaku.Taisyo_Syu.value,idBox,0);">
        			<%
        			for aplngIdx = apintYear_First to  apintYear_Last
        				if (aplngIdx = apstrNendo) then	'システム年か？%>
        					<option value="<%=aplngIdx%>" selected><%=aplngIdx%></option>
        				<%else%>
        					<option value="<%=aplngIdx%>"><%=aplngIdx%></option><%
        				end if
        			next 
        			%>
        			</select>年
        			</div>
        		</td>
        	</tr>
        	<tr>
        		<td WIDTH="60px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
        			<font color="white">対象週</font>
        		</td>
        		<td noWrap HEIGHT="20px" WIDTH="340px" bgcolor="<% = GF_TABLE_FIELD %>">
        		<!--週-->
        		<div id="Syu"></div>
        		</td>
        	</tr>
        	<tr>
        		<td WIDTH="60px" bgcolor="<% = GF_TABLE_TITLE %>" nowrap>
        			<font color="white">検索条件</font>
        		</td>
        		<td nowrap bgcolor="<% = GF_TABLE_FIELD %>">
        			<input type="radio" value="0" name="rdoBetu" checked>業態別
        			<input type="radio" value="1" name="rdoBetu">地区別			
        		</td>
        	</tr>
        	</table>
		</td>
	</tr>
	</table>
	<input type="hidden" name="hidKigyoCd"		value="<% = aglngKigyoCd %>"><!--企業CD-->
	<input type="hidden" name="hidSyuCD"		value="<% = agstrSyuCD%>"> <!--システム週CD-->
	<input type="hidden" name="hidKessanM"      value="<% = apintKessanM%>"><!--決算月-->
	<input type="hidden" name="hidKessanD"      value="<% = apintKessanD%>"><!--決算日-->
	<input type="hidden" name="hidNendoFlg"     value="<% = apintNendoFlg%>"><!--年度ﾌﾗｸﾞ-->
	<input type="hidden" name="hidGetudoFlg"     value="<% = apintGetudoFlg%>"><!--月度ﾌﾗｸﾞ-->
	<input type="hidden" name="hidSyuSyonichi"   value="<%= apstrSyusyonichi%>"><!--週初日"yy/mm"-->
	<input type="hidden" name="hidSyuSyoyoubi"   value="<%= apstrSyusyoyoubi%>"><!--週初曜日-->
	<input type="hidden" name="hidSyuSyoM"		value="<% = right("00" & cstr(left(apstrSyusyonichi,2)-1),2)%>"> <!--週初月"mm"-->
	<input type="hidden" name="hidSyuSyoD"		value="<% = right("00" & right(apstrSyusyonichi,2),2)%>"><!--週初日"dd"-->
	<input type="hidden" name="hidSyonichi"     value=""><!--検索週の初日-->
	<input type="hidden" name="hidMatubi"       value=""><!--検索週の最終日-->
	<input type="hidden" name="hidNenSyonichi"     value=""><!--検索年度の初日-->
	<input type="hidden" name="hidNenSyuSyoyoubi"   value=""><!--検索年度の初曜日-->
	<input type="hidden" name="hidSyuHani"      value=""><!--検索週の範囲-->
	<input type="hidden" name="hidPhase" value="1">      <!--検索画面フェイズ-->
	<input type="hidden" name="hidKitenbi"		value="<% = agstrKitenbi %>"><!--基準日-->
	</form>
</body>
<script language="javascript">
<!--
function onLoadLogic() {
    cfChkSyuCD(<%=apstrNendo%>,<%=cstr(apintSyuCD)%>);
    cfGetChangeSyucd(document.frmKensaku.Taisho_Year.value-<%=apintNendoFlg%>,document.frmKensaku.Taisyo_Syu.value,idBox,0);
    frmKensaku.Taisho_Year.focus();
}
function cfChkSyuCD(xYear,xSyuCD) {
    var xSyonichi;                                              //週初日
    var xSyuYoubi = document.frmKensaku.hidSyuSyoyoubi.value;   //週初曜日
    var xInterval=0;
    var xHtml;
    
    if (eval(xSyuCD) < 10) {
        xSyuCD = "0" + eval(xSyuCD)
    }
    
    
    //取得した曜日と週初曜日の間隔を算出・第1週の最終日が週初日の場合は５３週
    
    <%for aplngIdx = 0 to 4%>
    if (xYear==<%=cint(aplngIdx) + cint(apintYear_First)%>) {
        xInterval=<%=agintYear(aplngIdx)%>;
    }
    <%next%>
    
    if (eval(xInterval)==53) {
        xHtml = "";
        xHtml = xHtml + "<select size=1 name='Taisyo_Syu' style='HEIGHT: 20px; WIDTH: 55px'";
        xHtml = xHtml + " onchange='cfGetChangeSyucd(document.frmKensaku.Taisho_Year.value-<%=apintNendoFlg%>,this.value,idBox,0);'>";
        <%for aplngIdx = 1 to  53%>
        xHtml = xHtml + "<option value=<%=right("00" & aplngIdx,2)%>><%=aplngIdx%></option>";
        <%next%>
        xHtml = xHtml + "</select>週　<label id='idBox'></label>";
        Syu.innerHTML=xHtml;
        
        document.frmKensaku.Taisyo_Syu.value=xSyuCD;
    } else {
        xHtml = "";
        xHtml = xHtml + "<select size=1 name='Taisyo_Syu' style='HEIGHT: 20px; WIDTH: 55px'";
        xHtml = xHtml + " onchange='cfGetChangeSyucd(document.frmKensaku.Taisho_Year.value-<%=apintNendoFlg%>,this.value,idBox,0);'>";
        <%for aplngIdx = 1 to  52%>
        xHtml = xHtml + "<option value=<%=right("00" & aplngIdx,2)%>><%=aplngIdx%></option>"
        <%next%>
        xHtml = xHtml + "</select>週　<label id='idBox'></label>"
        Syu.innerHTML=xHtml;
        if (xSyuCD==53) {
            document.frmKensaku.Taisyo_Syu.value=52;
        } else {
            document.frmKensaku.Taisyo_Syu.value=xSyuCD;
        }
    }
}
-->
</script>
</html>
<%
End Sub

function afGetChangeSyucd()
'************************************************************************
'*  関数名      : function afGetChangeSyucd() 
'*  機能概要    : 週CDから対象週の初日と最終日を取得
'*  引数        : xYear:対象年(9),xSyucd:対象週CD(99),xLabelId:ラベルID
'*  戻り値      : 
'*  備考        :
'*  更新履歴    : 2002/03/01 Ver 001 版数を001とする  by 宮城
'*              : Rev 21.12.28 No.265 ASPIT売上・在庫棚卸・損益機能のマルチブラウザ対応（優先度：中）（s-1126） by 吉村
'************************************************************************
Dim aplngIdx
%>
<script language="javascript">
<!--
function cfGetChangeSyucd(xYear, xSyuCD, xLabelId, xFlg) {
    var xSyonichi;                                              //週初日
    var xSyuYoubi = document.frmKensaku.hidSyuSyoyoubi.value;   //週初曜日
    var xSyuLast;                                               //週末日
    var xIdx=0;                                                 //日付間隔格納
    var xInterval=0;                                            //曜日間隔
    var xYoubiCD=0;                                             //曜日CD
    var xStrDate;                                               //対象週初日
    var xLasDate;                                               //対象週末日
    var xDate;                                                  //結果格納
                
    xSyonichi= new Date(xYear, document.frmKensaku.hidSyuSyoM.value, document.frmKensaku.hidSyuSyoD.value);
    //週初日の曜日を取得
    xYoubiCD = xSyonichi.getDay() + 1;
    //単純に*7
    xIdx=eval(xSyuCD)*7-7;
    //週初日に上記の変数分日にち追加
    xSyonichi.setDate(xSyonichi.getDate() + xIdx);
    //取得した曜日と週初曜日の間隔を算出
    xInterval=eval(xYoubiCD)-eval(xSyuYoubi);
    if (eval(xInterval)<0) {
        xInterval=eval(xInterval)+6;
    } else {
        xInterval=eval(xInterval)-1;
    }
    //算出された間隔分日にち削除
    xSyonichi.setDate(xSyonichi.getDate() - eval(xInterval));
    //対象週の最終日を算出
    xSyuLast = new Date(xSyonichi);
    xSyuLast.setDate(xSyuLast.getDate() + 6);
    
    if (xFlg==0) {
        //隠し項目として格納
        xStrDate=(xSyonichi.getUTCFullYear()) + "/";
        if (xSyonichi.getUTCMonth() <= 8) {
            xStrDate=xStrDate + "0" + (xSyonichi.getUTCMonth() + 1) + "/";
        } else {
            xStrDate=xStrDate + (xSyonichi.getUTCMonth() + 1) + "/";
        }
        if (xSyonichi.getUTCDate() <= 9) {
            xStrDate=xStrDate + "0" + (xSyonichi.getUTCDate());
        } else {
            xStrDate=xStrDate + (xSyonichi.getUTCDate());
        }
        document.frmKensaku.hidSyonichi.value=(xSyonichi.getUTCFullYear()) + "/" + (xSyonichi.getUTCMonth() + 1) + "/" + (xSyonichi.getUTCDate());
        xStrDate=(xSyuLast.getUTCFullYear()) + "/";
        if (xSyuLast.getUTCMonth() <= 8) {
            xStrDate=xStrDate + "0" + (xSyuLast.getUTCMonth() + 1) + "/";
        } else {
            xStrDate=xStrDate + (xSyuLast.getUTCMonth() + 1) + "/";
        }
        if (xSyonichi.getUTCDate() <= 9) {
            xStrDate=xStrDate + "0" + (xSyuLast.getUTCDate());
        } else {
            xStrDate=xStrDate + (xSyuLast.getUTCDate());
        }
        document.frmKensaku.hidMatubi.value=(xSyuLast.getUTCFullYear()) + "/" + (xSyuLast.getUTCMonth() + 1) + "/" + (xSyuLast.getUTCDate());
        
        //対象週初日をformat
        xStrDate=(xSyonichi.getUTCFullYear()) + "年";
        if (xSyonichi.getUTCMonth() <= 8) {
            xStrDate=xStrDate + "0" + (xSyonichi.getUTCMonth() + 1) + "月";
        } else {
            xStrDate=xStrDate + (xSyonichi.getUTCMonth() + 1) + "月";
        }
        
        if (xSyonichi.getUTCDate() <= 9) {
            xStrDate=xStrDate + "0" + (xSyonichi.getUTCDate()) + "日";
        } else {
            xStrDate=xStrDate + (xSyonichi.getUTCDate()) + "日";
        }
        xStrDate=xStrDate + "(" + (cfGetYoubimei(xSyonichi.getUTCDay())) + ")";
        
        //対象週末日をformat
        xLasDate=(xSyuLast.getUTCFullYear()) + "年";
        if (xSyuLast.getUTCMonth() <= 8) {
            xLasDate=xLasDate + "0" + (xSyuLast.getUTCMonth() + 1) + "月";
        } else {
            xLasDate=xLasDate + (xSyuLast.getUTCMonth() + 1) + "月";
        }
        if (xSyuLast.getUTCDate() <= 9) {
            xLasDate=xLasDate + "0" + (xSyuLast.getUTCDate()) + "日";
        } else {
            xLasDate=xLasDate + (xSyuLast.getUTCDate()) + "日";
        }
        xLasDate=xLasDate + "(" + (cfGetYoubimei(xSyuLast.getUTCDay())) + ")"
        
        xDate = xStrDate + "～" + xLasDate;
        
        //指定されたLABEL&隠し項目に貼り付け
        xLabelId.innerHTML=xDate;
        document.frmKensaku.hidSyuHani.value=xDate;
        return true;
    } else {
        //対象週初日をformat
        xStrDate=(xSyonichi.getUTCFullYear()) + "/";
        if (xSyonichi.getUTCMonth() <= 8) {
            xStrDate=xStrDate + "0" + (xSyonichi.getUTCMonth() + 1) + "/";
        } else {
            xStrDate=xStrDate + (xSyonichi.getUTCMonth()) + "/";
        }
        if (xSyonichi.getUTCDate() <= 9) {
            xStrDate=xStrDate + "0" + (xSyonichi.getUTCDate());
        } else {
            xStrDate=xStrDate + (xSyonichi.getUTCDate());
        }
        //検索年度の初曜日を取得
        document.frmKensaku.hidNenSyuSyoyoubi.value=xSyonichi.getUTCDay();
        document.frmKensaku.hidNenSyonichi.value=xStrDate;
        return true;}
}
function cfGetYoubimei(xCode)
{
	var xAns
	if (xCode==0){xAns="日";}
	if (xCode==1){xAns="月";}
	if (xCode==2){xAns="火";}
	if (xCode==3){xAns="水";}
	if (xCode==4){xAns="木";}
	if (xCode==5){xAns="金";}
	if (xCode==6){xAns="土";}
	return xAns;
}
-->
</script>
<%
end function
%>

<%
function afGetTenpoCSV()
'************************************************************************
'*  関数名　　: function afGetTenpoCSV() 
'*  版数　　　: 001
'*  機能概要　: 店舗CSVを取得(閉店店舗対応)
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2010/05/17 Rev10.5.17 新規作成 by 宮本
'************************************************************************
	
	afGetTenpoCSV= false
	
	'閉店店舗を含まない店舗データを取得：本部＋店舗
	If Not cfGetTenpoCSV(aglngKigyoCd, Session("LogonId"), 1, Right(Session("PROCID"),1), astrReqSelKigyoTenpoCSV, True, false, agstrKitenbi, true) Then
		Call csOutputLogTxt(err.number, "afGetTenpoCSV(kensaku.asp):店舗CSV取得ｴﾗｰ", "Error", "gfr100")
		agintError = SQL_NG
		Exit Function
	End If
		
	afGetTenpoCSV= true
	
End function
%>

<%
Function afGetTenpo()
'************************************************************************
'*  関数名　　: function afGetTenpo() 
'*  版数　　　: 001
'*  機能概要　: 検索条件の店舗ﾃﾞｰﾀ取得
'*  引数　　　: 無し
'*  戻り値　　: 成功 ⇒ True、失敗 ⇒ False
'*  備考　　　:
'*  更新履歴　: 2010/05/17 Rev10.5.17 新規作成 by 宮本
'************************************************************************
	Dim xSql
	Dim xstrTenpoFlg

	afGetTenpo = False
	
	'店舗ﾏｽﾀからﾃﾞｰﾀ取得
	xSql = " SELECT 店舗CD,店舗名称" & _
			   " FROM M_店舗" & _
			   " WHERE 企業CD=" & aglngKigyoCd & _
			   " AND 店舗CD In (" & astrReqSelKigyoTenpoCSV & ")" & _
			   " ORDER BY 店舗CD" 
	
	xstrTenpoFlg = cfMkArraySearchData(xSql,aplngTenpoCnt,apstrTenpoData,True)
	
	select case xstrTenpoFlg
	case SQL_NG
	'ｴﾗｰ
		Call csOutputLogTxt(err.number,"afGetTenpo(kensaku.asp):" & err.Description & "【SQL】" & xSql, "Error", "gfr100")
		agintError = 99
		exit function
	case SQL_DATA_NONE
	'検索ﾃﾞｰﾀ無し
		agintError = 1
		exit function
	end select

	'正常終了
	afGetTenpo = true
	
End Function
%>

<%
Sub asErrorHTML()
'************************************************************************
'*  関数名　　: Sub asErrorHTML() 
'*  版数　　　: 001
'*  機能概要　: エラーHTML文作成
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/01 Ver 001 版数を001とする  by 宮城
'************************************************************************
%>
	<script Language="JavaScript">
	<!--
	function GotoError()
	{
		top.location.href = "error.asp?errorCd=<% = agintError %>";
	}
	-->
	</script>
	<body OnLoad="GotoError();"></body>
<%
End Sub
%>
<%
function afSyuKeisan(xFrom,xTo,xSyonichi,xSyoyoubi,xNendoFlg)
'************************************************************************
'*  関数名　　: function afSyuKeisan() 
'*  版数　　　: 001
'*  機能概要　: 対象年度の週を調べる
'*  引数　　　: 無し
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: 2002/03/28 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintidx
Dim apstrYear
Dim apstrDate
Dim apidx
Dim apTemp

	redim preserve agintYear(5)
	apidx = 0
	for apintidx = xFrom to cint(xTo) + 1
	
		if xNendoFlg = "0" or cstr(xSyonichi) = "01/01" then
			apstrYear = apintidx
		else
			apstrYear = apintidx -1
		end if
		apstrDate = apstrYear & "/" & xSyonichi
		
		agintYear(apidx) = afGetChangeSyucd2(xSyoyoubi,apstrDate,"01")
		
		apidx = apidx + 1
	next
	
	for apintidx = 0 to 4
		apTemp = datediff("d",agintYear(apintidx),agintYear(cint(apintidx) + 1))
		if (cint(apTemp) / 7) = 52 then
			agintYear(apintidx) = 52
		else
			agintYear(apintidx) = 53
		end if
	next

end function

function afGetChangeSyucd2(xFirstWeekday,xFirstday,xSyucd)
'************************************************************************
'*  関数名　　: function afGetChangeSyucd() 
'*  版数　　　: 001
'*  機能概要　: 週CDから対象週の初日を取得
'*  引数　　　: xFirstWeekday:週初曜日(9),xFirstday:週初日(yyyy/mm/dd)
'*  引数　　　: xSyucd:週CD(99)
'*  戻り値　　: 対象週の初日(yyyy/mm/dd)
'*  備考　　　:
'*  更新履歴　: 2001/11/02 Ver 001 版数を001とする  by 宮城
'************************************************************************
Dim apintCnt
Dim apintinterval
Dim apstrDate
Dim apintidx

	apintidx = 0
	apstrDate = xFirstday
	
	apintidx = cint(cint(xSyucd)-1) * 7
	apstrDate = dateadd("d",apintidx,datevalue(apstrDate))
	
	apintCnt = weekday(cdate(format(apstrDate,"yyyy/mm/dd")))
	
	apintinterval = cint(apintCnt) - cint(xFirstWeekday)
	
	if apintinterval >= 0 then
		apintCnt = apintinterval
	else
		apintCnt = cint(apintinterval) + 7
	end if
	
	apstrDate = dateadd("d",-cint(apintCnt),cdate(apstrDate))	
	
	afGetChangeSyucd2 = format(apstrDate,"yyyy/mm/dd")
	
end function
%>