<%@ Language=VBScript %>
<% Option Explicit %>
<%
'************************************************************************
'*  ファイル名	: RunDate_ajax.asp
'*  機能概要	: 棚卸日選択レイヤーのajax処理
'*  備考		: 
'*  更新履歴    : Rev 13.11.6 新規作成 by 原田
'*          　	: Rev 14.1.20 棚卸ｶﾚﾝﾀﾞｰ制御追加 by酒匂
'************************************************************************
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../../../food/common_t/include.asp"-->
<!--#INCLUDE FILE="../../../food/common/putlog.asp" -->
<!--#INCLUDE FILE="../../../food/common_t/selectbox_param/include.asp"-->

<script language="JavaScript">
<!--

    // 棚卸日画面クローズ
    function afCloseRunDateWindow(apSelectDate, apSelectWeek) {
        
        //棚卸日画面クローズ
        <% If Request("hidTablet") = "true" Then %>
            cfClosePopupSecond();
        <% Else %>
            cfClosePopup();
        <% End If %>
        
        //選択日をセレクトボックスへ反映
        document.getElementById("idYear").value = apSelectDate.slice(0, 4);
        document.getElementById("idMonth").value = apSelectDate.slice(5, 7);
        document.getElementById("idDay").value = apSelectDate.slice(8, 10);
        document.getElementById("lblYoubi").innerHTML = "(" + apSelectWeek + ")"
    }
-->
</script>

<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<link rel="StyleSheet" type="text/css" href="<% = GG_STYLESHEET %>">
<title>棚卸実施日</title>
</head>

<%
Dim		aplngKigyoCd
Dim     aplngKessan
Dim     apintGetudo
Dim     apintInitDate
Dim     apintDayKubun
Dim     aplngTenpoCd
Dim     aplngBumonCd

Dim		aplngRunDateCnt
Dim		apstrRunDateData()
Dim     apRunDate(99)
Dim     apStartDay
Dim     apStartDay2
Dim     apEndDay
Dim     apEndDay2
Dim     apEndFlg
Dim		aplngCalenderCnt
Dim		apstrCalenderData()

Call asMain()

Sub asMain()
	Dim xIdx
	Dim xStartDay
	Dim xEndDay
	
	' 値取得
	aplngKigyoCd = Request("hidKigyoCd")
    aplngKessan  = Request("hidKessanDay")
    apintGetudo  = Request("hidGetudoFlg")
    apintInitDate = Request("hidInitDate")
    apintDayKubun = Request("hidSystemDate")
    aplngTenpoCd = Request("hidTenpoCd")
    aplngBumonCd = Request("hidBumonCd")
    
    ' 接続エラー処理
	If cfConnectDatabase = false Then
		Call csOutputLogTxt(Err.Number, "asMain(RunDate.asp) データベースエラー：" & Err.Description, "Error", "GGF209")
		Call asErrorHTML(99)
		Exit Sub
	End If
 
    '■店舗コード取得
    aplngTenpoCd = cfGetTenpoCd_Param(G_CON_FC_MODE_NORMAL, aplngKigyoCd, Trim(Session("LogonId")), G_CON_TENPO_KBN_ALL, apStartDay, aplngKigyoCd, aplngTenpoCd, 0)
    
    '■M_在庫コントロールを検索 
	If afSearchRunDate  = False Then
		Call cfCloseDatabase()
		Exit Sub
	End If

    '■開始日～終了日を取得
    'Call csGetGetudoDate(DateAdd("m", "1", apstrRunDateData(0,0)), aplngKessan, apintGetudo, apStartDay, apEndDay)
    
    '■棚卸実施日を取得,表示
    Call asGetRunDate()

	Call cfCloseDatabase()
	Exit Sub
End Sub
%>

<%
Function afSearchRunDate()
'************************************************************************
'*  関数名      : Function afSearchRunDate
'*  版数        : 001
'*  機能概要    : M_在庫コントロールを検索 
'*  引数        : 無し
'*  戻り値      : True:正常 False:異常
'*  備考        :
'*  更新履歴    : Rev 13.11.06 新規作成 by 原田
'*          　	: Rev 14.1.20 棚卸ｶﾚﾝﾀﾞｰ制御追加 by酒匂
'************************************************************************
	Dim xSql

	afSearchRunDate = False

    xSql = ""
	xSql = xSql & " SELECT "
	xSql = xSql & "  締年月 "
	xSql = xSql & " ,月末棚卸区分 "
	xSql = xSql & " ,曜日棚卸区分1 "
	xSql = xSql & " ,曜日棚卸区分2 "
	xSql = xSql & " ,曜日棚卸区分3 "
	xSql = xSql & " ,曜日棚卸区分4 "
	xSql = xSql & " ,曜日棚卸区分5 "
	xSql = xSql & " ,曜日棚卸区分6 "
	xSql = xSql & " ,曜日棚卸区分7 "
	xSql = xSql & " ,棚卸ｶﾚﾝﾀﾞｰ使用区分 "
	
	xSql = xSql & " FROM "
	xSql = xSql & " M_在庫コントロール "
	
	xSql = xSql & " WHERE "
    xSql = xSql & " 企業CD = " & aplngKigyoCd
	
	Select Case cfMkArraySearchData(xSql, aplngRunDateCnt, apstrRunDateData, false)
		Case SQL_SUCCESS
		Case SQL_DATA_NONE
			Call asErrorHTML(1)
			Exit Function
		Case Else
			Call csOutputLogTxt(Err.Number, "afGetRunDate(RunDate.asp) " & Err.Description & "：" & xSql, "Error", "GGF209")
			Call asErrorHTML(99)
			Exit Function
	End Select


    '■開始日を取得
    Call csGetGetudoDate(DateAdd("m", "1", apstrRunDateData(0,0)), aplngKessan, apintGetudo, apStartDay, apEndDay)
    '■終了日を取得
    Call csGetGetudoDate(DateAdd("m", "2", apstrRunDateData(0,0)), aplngKessan, apintGetudo, apStartDay2, apEndDay2)

    '棚卸ｶﾚﾝﾀﾞｰを使用する場合、在庫期間内の棚卸日を棚卸実績データを取得
    If apstrRunDateData(9,0) <> "0" Then
        xSql = ""
        xSql = xSql & " SELECT M_棚卸ｶﾚﾝﾀﾞｰ.棚卸日,Isnull(件数,0),金額 FROM M_棚卸ｶﾚﾝﾀﾞｰ"
        xSql = xSql & " LEFT JOIN ("
        xSql = xSql & "         SELECT 年月日,ISNULL(COUNT(企業CD),0) AS 件数,ISNULL(SUM(棚卸金額),0) AS 金額"
        xSql = xSql & "         FROM G_棚卸F"
        xSql = xSql & "         WHERE 企業CD = " & aplngKigyoCd
        xSql = xSql & "           AND 店舗CD = " & aplngTenpoCd
        If Not aplngBumonCd = 0 Then 
            xSql = xSql & "       AND 部門CD = " & aplngBumonCd
	    End If
	     xSql = xSql & "        GROUP BY 年月日"
	    xSql = xSql & " ) TMP_棚卸"
	    xSql = xSql & " ON  M_棚卸ｶﾚﾝﾀﾞｰ.棚卸日=TMP_棚卸.年月日"
	    xSql = xSql & " WHERE "
        xSql = xSql & " M_棚卸ｶﾚﾝﾀﾞｰ.企業CD = " & aplngKigyoCd
        If apstrRunDateData(9,0) = "1" Then     '企業単位
            xSql = xSql & " AND M_棚卸ｶﾚﾝﾀﾞｰ.店舗CD = 0"
        Else                                    '店舗単位
            xSql = xSql & " AND M_棚卸ｶﾚﾝﾀﾞｰ.店舗CD = " & aplngTenpoCd
        End If
        xSql = xSql & " AND M_棚卸ｶﾚﾝﾀﾞｰ.棚卸日 BETWEEN '" & apStartDay & "' AND '" & apEndDay2 & "' " 
        
        Select Case cfMkArraySearchData(xSql, aplngCalenderCnt, apstrCalenderData, false)
		    Case SQL_SUCCESS
		    Case SQL_DATA_NONE
			    Call asErrorHTML(1)
			    Exit Function
		    Case Else
			    Call csOutputLogTxt(Err.Number, "afGetRunDate(RunDate.asp) " & Err.Description & "：" & v, "Error", "GGF209")
			    Call asErrorHTML(99)
			    Exit Function
	    End Select
    End If



	afSearchRunDate = True
End Function
%>

<%
Sub asGetRunDate()
'************************************************************************
'*  関数名      : Function afGetRunDate
'*  版数        : 001
'*  機能概要    : 棚卸実施日を取得
'*  引数        : 無し
'*  戻り値      : 無し
'*  備考        :
'*  更新履歴    : Rev 13.11.06 新規作成 by 原田
'*          　	: Rev 14.1.20 棚卸ｶﾚﾝﾀﾞｰ制御追加 by酒匂
'************************************************************************
    Dim xIdx   
    Dim xTo
    Dim xCount
    Dim xMoney
%>

<% If Request("hidTablet") = "true" Then %>
    <div>
<% Else %>
    <div style="padding-left:10px; padding-right:10px;">
<% End If %>
<table width="100%" border="1" cellspacing="1" cellpadding="1" align="center" bordercolor="<% = GG_TABLE_BORDERCOLOR %>" bordercolordark="<% = GG_TABLE_BORDERCOLORDARK %>" bordercolorlight="<% = GG_TABLE_BORDERCOLORLIGHT %>">
<colgroup>
    <col>
    <col width = "25%">
    <col width = "25%">
</colgroup>
<tr>
    <td bgcolor="<% = GG_TABLE_TITLE %>" align="center">
        <font color="white">棚卸実施日</font>
    </td>
    <td bgcolor="<% = GG_TABLE_TITLE %>" align="center">
        <font color="white">棚卸件数</font>
    </td>
    <td bgcolor="<% = GG_TABLE_TITLE %>" align="center">
        <font color="white">棚卸金額</font>
    </td>    
</tr>


<% 
'棚卸ｶﾚﾝﾀﾞｰを使用しない
If apstrRunDateData(9,0) = "0" Then
%>
    <!-- 当月 -->
    <% '曜日毎の実施日を取得(月度開始日～システム日付-apintDayKubun）
        If CDate(apEndDay) > CDate(Now - apintDayKubun) Then
            xTo = Now - apintDayKubun
        Else
            xTo = apEndDay
        End If

        For xIdx = CDate(apStartDay) To CDate(xTo)
            If CLng(apstrRunDateData(Weekday(xIdx)+1, 0)) = 1 Then
    %>
            <tr>
                <td bgcolor="<% = GG_TABLE_FIELD %>" align="center" style="height:24px;">
                    <a href="JavaScript:;" onClick="afCloseRunDateWindow(this.id,'<%= Weekdayname(Weekday(xIdx),True) %>');" id=<%= xIdx %> ><%= xIdx %></a>
                </td>
                <% Call afSettledCheck(xIdx,xCount,xMoney)%>
                <td bgcolor="<% = GG_TABLE_FIELD %>" align="right">
                    <% =  xCount %>
                </td>                
                <td bgcolor="<% = GG_TABLE_FIELD %>" align="right">
                    <% =  xMoney %>
                </td>               
            </tr>
            <% End If %>  
        <% Next %>
        
        <!--月末日が既に表示されているか確認--><!--月末棚卸区分=1(実施する)の場合-->
        <% 
        If CLng(apstrRunDateData(Weekday(apEndDay)+1, 0)) = 0 Then 
        %>
            <% If apstrRunDateData(1,0) = "1" Then %>
                <!-- 算出システム日付が終了日より前ならばリンク表示無し -->
                <tr>
                <% If Format(Now - apintDayKubun,"yyyy/mm/dd") < apEndDay Then %>
                    <td bgcolor="<% = GG_TABLE_FIELD %>" align="center"><%= apEndDay %></td>
                    <% apEndFlg = true %>
                <% Else %>
                    <td bgcolor="<% = GG_TABLE_FIELD %>" align="center">
                        <a href="JavaScript:;" onClick="afCloseRunDateWindow(this.id,'<%= Weekdayname(Weekday(apEndDay),True) %>');" id=<%= apEndDay %> ><%= apEndDay %></a>
                        <% apEndFlg = false %>
                    </td>
                <% End If %>
                <% Call afSettledCheck(apEndDay,xCount,xMoney) %>
                <td bgcolor="<% = GG_TABLE_FIELD %>" align="right">
                    <% =  xCount %>
                </td>                
                <td bgcolor="<% = GG_TABLE_FIELD %>" align="right">
                    <% =  xMoney %>
                </td>   
                </tr>  
            <% End If %>   
        <% End If %>


    <!--翌月 -->
    <% If apEndFlg = false Then %>
        <% '曜日毎の実施日を取得(月度開始日～システム日付-apintDayKubun）
            If CDate(apEndDay2) > CDate(Now - apintDayKubun) Then
                xTo = Now - apintDayKubun
            Else
                xTo = apEndDay2
            End If

            For xIdx = CDate(apStartDay2) To CDate(xTo)
                If CLng(apstrRunDateData(Weekday(xIdx)+1, 0)) = 1 Then
        %>
                <tr>
                    <td bgcolor="<% = GG_TABLE_FIELD %>" align="center" style="height:24px;">
                        <a href="JavaScript:;" onClick="afCloseRunDateWindow(this.id,'<%= Weekdayname(Weekday(xIdx),True) %>');" id=<%= xIdx %> ><%= xIdx %></a>
                    </td>
                    <% Call afSettledCheck(xIdx,xCount,xMoney) %>
                    <td bgcolor="<% = GG_TABLE_FIELD %>" align="right">
                        <% =  xCount %>
                    </td>                
                    <td bgcolor="<% = GG_TABLE_FIELD %>" align="right">
                        <% =  xMoney %>
                    </td>     
                </tr>
                <% End If %>  
            <% Next %>
            
            <!--月末日が既に表示されているか確認--><!--月末棚卸区分=1(実施する)の場合-->
            <% 
            If CLng(apstrRunDateData(Weekday(apEndDay2)+1, 0)) = 0 Then 
            %>
                <% If apstrRunDateData(1,0) = "1" Then %>
                    <tr>
                    <!-- 算出システム日付が終了日より前ならばリンク表示無し -->
                    <% If Format(Now - apintDayKubun,"yyyy/mm/dd") < apEndDay2 Then %>
                        <td bgcolor="<% = GG_TABLE_FIELD %>" align="center"><%= apEndDay2 %></td>
                        <% apEndFlg = true %>
                    <% Else %>
                        <td bgcolor="<% = GG_TABLE_FIELD %>" align="center">
                            <a href="JavaScript:;" onClick="afCloseRunDateWindow(this.id,'<%= Weekdayname(Weekday(apEndDay2),True) %>');" id=<%= apEndDay2 %> ><%= apEndDay2 %></a>
                            <% apEndFlg = false %>
                        </td>
                    <% End If %>
                    <%Call afSettledCheck(apEndDay2,xCount,xMoney)%>
                    <td bgcolor="<% = GG_TABLE_FIELD %>" align="right">
                        <% =  xCount %>
                    </td>                
                    <td bgcolor="<% = GG_TABLE_FIELD %>" align="right">
                        <% =  xMoney %>
                    </td>                 
                    </tr>  
                <% End If %>   
            <% End If %>
    <% End If %>
<% 
Else
'棚卸ｶﾚﾝﾀﾞｰを使用する場合
    For xIdx = 0 To aplngCalenderCnt -1
%>  
                <tr>
                <% If Format(Now - apintDayKubun,"yyyy/mm/dd") < apstrCalenderData(0,xIdx) Then %>
                    <td bgcolor="<% = GG_TABLE_FIELD %>" align="center"><%= apstrCalenderData(0,xIdx) %></td>
                <% Else %>
                    <td bgcolor="<% = GG_TABLE_FIELD %>" align="center">
                        <a href="JavaScript:;" onClick="afCloseRunDateWindow(this.id,'<%= Weekdayname(Weekday(apstrCalenderData(0,xIdx)),True) %>');" id=<%= apstrCalenderData(0,xIdx) %> ><%= apstrCalenderData(0,xIdx) %></a>
                        <% apEndFlg = false %>
                    </td>
                <% End If %>
                <td bgcolor="<% = GG_TABLE_FIELD %>" align="right">
                <% If ccur(apstrCalenderData(1,xIdx)) = 0 Then %>
                    &nbsp;
                <% Else %>
                    <% =  FormatNumber(ccur(apstrCalenderData(1,xIdx)),0)  %>
                 <% End If %>
                </td>                
                <td bgcolor="<% = GG_TABLE_FIELD %>" align="right">
                <% If ccur(apstrCalenderData(1,xIdx)) = 0 Then %>
                    &nbsp;
                <% Else %>
                    <% =  FormatNumber(ccur(apstrCalenderData(2,xIdx)),0)  %>
                 <% End If %>
                </td>    
                </td>   
                </tr>  
<% 
    Next
End If
%>  


</table>
</div>
<div align="right">
    <% If Request("hidTablet") = "true" Then %>
        <input type="button" name="btnClose" value="閉じる" style="width:80px; margin-right:48px; margin-top:20px; margin-bottom:20px;" onclick="cfClosePopupSecond();">
    <% Else %>
        <input type="button" name="btnClose" value="閉じる" style="width:80px; margin-right:48px; margin-top:20px; margin-bottom:20px;" onclick="cfClosePopup();">
    <% End If %>
    
</div>
</html>

<% End Sub %>


<%
Function afSettledCheck(xIdx,xCount,xMoney)
'************************************************************************
'*  関数名      : Function afSettledCheck
'*  版数        : 001
'*  機能概要    : 制御入力済み判定
'*  引数        : xIdx:対象日付
'*  戻り値      : True:正常 False:異常
'*  　　        : xCount:棚卸件数
'*  　　        : xMoney:棚卸金額
'*  備考        :
'*  更新履歴    : Rev 13.11.06 新規作成 by 原田
'*          　	: Rev 14.1.20 棚卸ｶﾚﾝﾀﾞｰ制御追加 by酒匂
'************************************************************************
	Dim xSql
    Dim xTbl()
    Dim xCnt
    
	afSettledCheck = False

    xSql = ""
	'xSql = xSql & " SELECT 'X'"
	xSql = xSql & " SELECT ISNULL(COUNT(企業CD),0),ISNULL(SUM(棚卸金額),0)"
	
	xSql = xSql & " FROM "
	xSql = xSql & " G_棚卸F "
	
	xSql = xSql & " WHERE "
    xSql = xSql & "     企業CD = " & aplngKigyoCd
    xSql = xSql & " AND 年月日 = '" & xIdx & "'"
    xSql = xSql & " AND 店舗CD = " & aplngTenpoCd
    
    If Not aplngBumonCd = 0 Then 
        xSql = xSql & " AND 部門CD = " & aplngBumonCd
	End If
	
	Select Case cfMkArraySearchData(xSql, xCnt, xTbl, false)
		Case SQL_SUCCESS
		    If cLng(xTbl(0,0)) > 0 Then
		        xCount = FormatNumber(ccur(xTbl(0,0)),0) 
		        xMoney = FormatNumber(ccur(xTbl(1,0)),0) 
            Else		        
		        xCount = "&nbsp;"
		        xMoney = "&nbsp;"
		        afSettledCheck = True
		    End If 		
		Case SQL_DATA_NONE
		    afSettledCheck = True
		Case Else
			Call csOutputLogTxt(Err.Number, "afSettledCheck(RunDate.asp) " & Err.Description & "：" & xSql, "Error", "GGF209")
			Call asErrorHTML(99)
			Exit Function
	End Select
End Function
%>


<%
Sub asErrorHTML(pError)
'************************************************************************
'*  関数名　　: Sub asErrorHTML()
'*  版数　　　: 001
'*  機能概要　: DBエラー時のHTML文作成
'*  引数　　　: apintError
'*  戻り値　　: 無し
'*  備考　　　:
'*  更新履歴　: Rev 14.1.20 棚卸ｶﾚﾝﾀﾞｰ制御追加 by酒匂
'************************************************************************
    Dim xMsg  'エラーメッセージ

    'エラー分別
    select case pError
    case 1
        xMsg = "棚卸カレンダーに指定可能な棚卸日が<br>登録されていません"
    case 99
        xMsg = "処理がタイムアウトになりました<br>時間をおいて再度実行してください"
    end select
    
	
    'HTML作成
%>
<body onload="">
<center>
	<%If InStr(1, Request.ServerVariables("HTTP_USER_AGENT"), "Android") <> 0 Then%>
    <table border="0" cellspacing="0" cellpadding="0" align="center" height="50%" width="100%">
    <%Else%>
    <table border="0" cellspacing="0" cellpadding="0" align="center" height="80%" width="100%">
    <%End If%>
    <tr align="center">
        <td nowrap align="center"><font color="red"><strong><%=xMsg%></strong></font>
    </td></tr>
    </table>
    <div align="right">
    <% If Request("hidTablet") = "true" Then %>
        <input type="button" name="btnClose" value="閉じる" style="width:80px; margin-right:48px; margin-top:20px; margin-bottom:20px;" onclick="cfClosePopupSecond();">
    <% Else %>
        <input type="button" name="btnClose" value="閉じる" style="width:80px; margin-right:48px; margin-top:20px; margin-bottom:20px;" onclick="cfClosePopup();">
    <% End If %>
    </div>
</center>
</body>
</html>
<%
end sub
%>