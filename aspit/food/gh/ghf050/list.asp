<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名 : list.asp
'*  機能概要   : 発注状況照会(本部)の検索画面を作成
'*  備考       :
'*  更新履歴   : 2001/02/06 Ver 001 版数を001とする  by 林田
'*			   : 2001/04/02 Ver 002 初期画面表示の変更  by 山村
'*			   : 2001/04/17 Ver 003 METAﾀｸﾞの位置変更  by 林田
'*			   : Rev 12.8.16 イートアンドバックアップセンター対応 by 田坂
'************************************************************************

'************************************************************************
' INCLUDE 
'************************************************************************
	Dim aglngTotalData			'地区マスタトータルデータ
	Dim agstrTikuMData()		'地区マスタ格納用配列
	Dim agstrKigyoCD			'企業コード格納用
	Dim agStrSql				'SQL文文字列
	Dim agblnResultFlg			'結果フラグ
	Dim agstrMsg				'メッセージ

%>
<!--#INCLUDE FILE="../../common/include.asp"-->
<!--#INCLUDE FILE="common.asp"-->

<html>
<head>
	<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
	<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
	<link rel="StyleSheet" type="text/css" href="<% = ORDER_STYLESHEET %>">
</head>

<script type="text/javascript">
<!--

//検索画面初期時のコマンド画面、明細画面の変更処理
function afCommandRedraw()
{
	parent.fraCommand.location.href="command.asp";
	parent.fraMeisai.location.href="../null.asp";
}

//曜日名表示
function afGetYoubi()
{
	<% csGetDayname "document.frmSearch.Hattyu_Year","document.frmSearch.Hattyu_Month","document.frmSearch.Hattyu_Day","Hattyu" %>
	return true;
}

//日付コントロール無効化
function asjDisableDate() {
    asjChangeDisableDate(true);
}

//日付コントロール有効化
function asjEnableDate() {
    asjChangeDisableDate(false);
}

//日付コントロール有効・無効制御
function asjChangeDisableDate(jFlag) {
    document.frmSearch.Hattyu_Year.disabled = jFlag;
    document.frmSearch.Hattyu_Month.disabled = jFlag;
    document.frmSearch.Hattyu_Day.disabled = jFlag;
}
-->
</script>
<%
	Call csGetCookie
	Call csSetCookie
%>
<script type="text/javascript" src="../../common/javascript/jquery.js"></script>
<script type="text/javascript">
    //=================================================
    // クッキー取得処理
    //=================================================
    function asjLoadCookieData() {

        // 表示件数
        asjLoadCookieData_select("selHyoujiKensuList");

        // 条件指定
        asjLoadCookieData_rdo("rdoDate", 2)
    }

    //=================================================
    // クッキー取得処理(ラジオボタン)
    //=================================================
    function asjLoadCookieData_rdo(jId, jMax) {
        var xValue
        var re

        xValue = csGetCookie(jId);
        re = new RegExp("[0-" + jMax + "]");
        if (!re.test(xValue)) {
            return;
        }

        $("#" + jId + "_" + xValue).attr('checked', 'checked');
        $("#" + jId + "_" + xValue).click();
    }

    //=================================================
    // クッキー取得処理(セレクトボックス)
    //=================================================
    function asjLoadCookieData_select(jId) {
        var xValue;
        xValue = csGetCookie(jId);
        if (xValue != "") {
            $("#" + jId).val(xValue);
        }
    }

    //=================================================
    // クッキー保存処理
    //=================================================
    function asjSaveCookieData() {

        // 表示件数
        asjSetCookieData_select("selHyoujiKensuList");

        // 条件指定
        asjSetCookieData_rdo("rdoDate");
    }

    //=================================================
    // クッキー保存処理(ラジオボタン)
    //=================================================
    function asjSetCookieData_rdo(jId) {
        csSetCookie(jId, $("input[name=" + jId + "]:checked").val());
    }

    //=================================================
    // クッキー保存処理(セレクトボックス)
    //=================================================
    function asjSetCookieData_select(jId) {
        csSetCookie(jId, $("#" + jId).val());
    }

</script>
<%	
	'メイン
	call asMain

Sub asMain()

	'セッションチェック
	if not cfSessionChk then exit sub
	
	'セッション変数を変数に格納
	agstrKigyoCD = Session("wk_ComCD")

    '本部ログイン時のみ表示
    If afIsHonbu Then
	    '地区名ゲット
	    if not afTikuM_Get then exit sub
    End If

%>
<body onload="asjLoadCookieData();frmCommand.submit();document.frmSearch.selHyoujiKensuList.focus();afCommandRedraw();afGetYoubi();">

	<center>
	<!-- 2001/04/02 追加 by  山村  start-->
		<!--ｺﾏﾝﾄﾞ部表示-->
		<form action="command.asp" method="POST" name="frmCommand" target="fraCommand">
		</form>
	<!-- 2001/04/02 追加 by  山村  end-->
		<form action="meisai.asp" method="post" name="frmSearch" target="fraMeisai" onsubmit="return false">
		<p>

			<table WIDTH="250px" HEIGHT="20px" BORDER="1" CELLSPACING="1" CELLPADDING="2" 
								bordercolor="<% = ORDER_TABLE_BORDERCOLOR %>" 
								bordercolordark="<% = ORDER_TABLE_BORDERCOLORDARK %>" 
								bordercolorlight="<% = ORDER_TABLE_BORDERCOLORLIGHT %>">
			
			
			<%	'検索結果表示件数%>
					<tr>
					
						<td NOWRAP WIDTH="60px" bgcolor="<% = ORDER_TABLE_TITLE %>">
							<font color="white">表示件数</font>
						</td>
						
						<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="4">

							<select size="1" id="selHyoujiKensuList" 
									name="selHyoujiKensuList" style="WIDTH:45px">
								<option value=5>5</option>
								<option value=10 selected>10</option>
								<option value=15>15</option>
								<option value=20>20</option>
								<option value=25>25</option>
							</select>件&nbsp;
							</td>
							
						<td ROWSPAN="4"  bgcolor="<% = ORDER_TABLE_FIELD %>">
							<INPUT TYPE="button" VALUE="入力リセット" id=reset1 name=reset1 style="width:75px"
							onclick="reset();afGetYoubi();asjLoadCookieData();">
						</td>
 
					</tr>
					<tr>
<%'追加 Rev 1.1.1 2001/11/26 by yamamura ---s %>
						<td NOWRAP WIDTH="60px" bgcolor="<% = ORDER_TABLE_TITLE %>">
							<font color="white">条件指定</font>
						</td>
						<td NOWRAP bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="4">
							<input type="radio" id="rdoDate_0" name="rdoDate" value="0" onclick="hidShitei.value=this.value;idDate.innerText='発注日';asjEnableDate();" checked><label for="rdoDate_0">発注日指定(確定分のみ)</label>
							<input type="radio" id="rdoDate_1" name="rdoDate" value="1" onclick="hidShitei.value=this.value;idDate.innerText='納品日';asjEnableDate();"><label for="rdoDate_1">納品日指定(未確定分含む)</label>
							<input type="radio" id="rdoDate_2" name="rdoDate" value="2" onclick="hidShitei.value=this.value;idDate.innerText='指定無し';asjDisableDate();"><label for="rdoDate_2">指定無し(発注締前のみ)</label>
							<input type="hidden" name="hidShitei" value="0"></td></tr>
<%'追加 Rev 1.1.1 2001/11/26 by yamamura ---e %>
<%				
				'発注日
				call asEditHTML_Hattyubi 

                '本部ログイン時のみ表示
                If afIsHonbu Then
                    '地区名
                    Call asEditHTML_TikuM
                End If
%>
			</table>
		</p>
		</form>
	</center>
</body>
</html>

<%
end sub
%>

<%
Function afTikuM_Get()
'************************************************************************
'*  関数名    : Function afTikuM_Get() 
'*  機能概要  : 検索条件部の地区名データセット
'*  引数      : 無し
'*  戻り値    : True:成功	False:失敗
'*  備考      :
'*  更新履歴  : 2001/02/06 Ver 001 版数を001とする  by 林田
'*  更新履歴  : Rev 12.8.16 イートアンドバックアップセンター対応 by 田坂
'************************************************************************

	afTikuM_Get = True

	'HTML作成		
	agStrSql = "SELECT M_地区.地区CD,M_地区.地区名称"
	agStrSql = agStrSql & " FROM M_地区"
	agStrSql = agStrSql & " WHERE M_地区.企業CD=" & Clng(agstrKigyoCD)

	'検索データの取得
	agblnResultFlg = cfMkArraySearchData(agStrSql,aglngTotalData,agstrTikuMData,True)

	select case agblnResultFlg
	case SQL_DATA_NONE,SQL_DATA_DEL
	'データ無し処理
		afTikuM_Get = False
		agstrMsg = "地区"
		call asNullHTML_Master()
		exit function
	case SQL_NG
	'Dbエラー時処理
		Call asOutputLogTxt("afTikuM_Get", "list.asp", agStrSql, "")
		afTikuM_Get = False
		call asErrorHTML_Master()
		exit function
	end select
	
end function

Sub asEditHTML_Hattyubi()
'************************************************************************
'*  関数名    : Sub asEditHTML_Hattyubi() 
'*  機能概要  : 発注日HTML文作成
'*  引数      : 無し
'*  備考      :
'*  更新履歴  : 2001/01/23 Ver 001 版数を001とする  by 林田
'************************************************************************
	Dim apintIdx		'ループカウンタ

	'HTML作成
	%>
	
	<tr>
		<td NOWRAP WIDTH="60px" HEIGHT="20px" bgcolor="<% = ORDER_TABLE_TITLE %>" >
			<font color="white" id="idDate">発注日</font>
		</td>

		<td noWrap width="230px" HEIGHT="20px" bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="4">

			<!--発注日年-->
			<select size="1" id="Hattyu_Year" name="Hattyu_Year" style="HEIGHT: 20px; WIDTH: 55px" onChange=afGetYoubi();>
				<%	For apintIdx = Clng(Year(Date())) - 2 to Clng(Year(Date())) + 2	%>
						<option value=<%=apintIdx%> 
								<%If Clng(apintIdx) = Clng(Year(Date())) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>年

			<!--発注日月-->
			<select size="1" id="Hattyu_Month" name="Hattyu_Month" style="HEIGHT: 20px; WIDTH: 45px" onChange=afGetYoubi();>
				<%	For apintIdx = 1 to 12	%>
						<option value=<%=apintIdx%> 
								<%If Clng(apintIdx) = Clng(Month(Date())) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>月

			<!--発注日日-->
			<select size="1" id="Hattyu_Day" name="Hattyu_Day" style="HEIGHT: 20px; WIDTH: 45px" onChange=afGetYoubi();>
				<%	For apintIdx = 1 to 31	%>
						<option value=<%=apintIdx%> 
								<%If Clng(apintIdx) = Clng(Day(Date())) Then %> selected <%End If%>>
								<%=apintIdx%></option>
				<%	Next	%>
			</select>日
			<FONT id="Hattyu"></FONT>
		</td>

	</tr>
<%
end sub
%>

<%
Sub asEditHTML_TikuM()
'************************************************************************
'*  関数名    : Sub asEditHTML_TikuM() 
'*  機能概要  : 地区マスタ表示HTML文作成
'*  引数      : 無し
'*  備考      :
'*  更新履歴  : 2001/01/24 Ver 001 版数を001とする  by 林田
'************************************************************************

	Dim aplngIdx		'ループカウンタ
	
%>
	<tr>
		<td NOWRAP WIDTH="60px" HEIGHT="20px" bgcolor="<% = ORDER_TABLE_TITLE %>">
		<font color="white">地区名</font>
		</td>
		<td NOWRAP WIDTH="230px" HEIGHT="20px" bgcolor="<% = ORDER_TABLE_FIELD %>" colspan="4">
			<select size="1" id="selTikuList" name="selTikuList" style="WIDTH:100%">
			<option value="NOSELECT" selected>選択なし</option>
			<%
			aplngIdx = 0
			Do until aplngIdx > ubound(agstrTikuMData,2)  
			%>
				<option value="<% = agstrTikuMData(0,aplngIdx) %>"><% = agstrTikuMData(1,aplngIdx) %></option>
			<%		
				aplngIdx = aplngIdx + 1
			Loop
			%>
			</select>
		</td>
	</tr>
<%
end sub

Sub asNullHTML_Master()
'************************************************************************
'*  関数名    : Sub asNullHTML_Master() 
'*  機能概要  : 検索データ無し時のHTML文作成
'*  引数      : 無し
'*  備考      :
'*  更新履歴  : 2001/01/23 Ver 001 版数を001とする  by 林田
'************************************************************************

	'HTML作成
	%>
    <script type="text/javascript">
	<!--
	function asMaster_NONE_HTML()
	{
		parent.location.href="data_none.asp?xMsg=" + '<%=agstrMsg%>' + "マスタにデータがありませんでした";
	}
	-->
	</script>
	<body onload="asMaster_NONE_HTML();">
	</body>
	</html>
	<%
end sub
%>

<%
Sub asErrorHTML_Master()
'************************************************************************
'*  関数名    : Sub asErrorHTML_Master() 
'*  機能概要  : Dbエラー時時のHTML文作成
'*  引数      : 無し
'*  備考      :
'*  更新履歴  : 2001/01/23 Ver 001 版数を001とする  by 林田
'************************************************************************

	'HTML作成
	%>

    <script type="text/javascript">
	<!--
	function asMaster_ERROR_HTML()
	{
		parent.location.href="data_none.asp?xMsg=データベースエラー(管理者に問い合わせてください)";
	}
	-->
	</script>
	<body onload="asMaster_ERROR_HTML();">
	</body>
	</html>
<%
end sub
%>
