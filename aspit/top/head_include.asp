<!-- head_include.asp -->
<%
'************************************************************************
'*  ファイル名  : head_include.asp
'*  機能概要    : ログオンユーザ情報を表示するasp
'*  備考        : フレームありの場合、『トップ画面のフレーム上部』に表示
'*              : パスワードの有効期限情報も表示
'*  更新履歴    : Rev 12.2.16 新規作成(head.aspから移植) by 鈴木
'************************************************************************
Dim apstrHead_ComName   'ﾛｸﾞｲﾝﾕｰｻﾞ表示用
Dim apstrHead_Onload    'onloadイベント
Dim apstrHead_PwMsg     'パスワード期限警告表示用

Dim apstrHead_FrameFlag 'フレームありフラグ
    apstrHead_FrameFlag = ""


Sub asHead_Main
'************************************************************************
'*  関数名      : Sub asHead_Main()
'*  機能概要    : メイン
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'************************************************************************
    
    If trim(SESSION("ComType"))="1" Then
        apstrHead_ComName = "ASPIT管理者"
    Else
        If trim(SESSION("UserName"))="" Then
            If trim(SESSION("ComType"))<>"4" Then
                apstrHead_ComName = SESSION("ComName") & "さん"
            Else
                apstrHead_ComName = SESSION("ComName") & "  " & SESSION("BrcName") & "さん"
            End If
        Else
            apstrHead_ComName = SESSION("UserName") & "さん"
        End If
    End If
    
    'パスワード有効期限チェック
    If not afHead_PwCheck() Then
        Exit Sub
    End If
    
    'HTML作成
    Call asHead_EditHtml
    
End Sub



Function afHead_PwCheck()
'************************************************************************
'*  関数名      : Function afHead_PwCheck()
'*  機能概要    : パスワードの有効期限チェック
'*  引数        : なし
'*  戻り値      : True:正常時、False:異常時
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'************************************************************************
Dim xSql
Dim xSysDate
Dim xTemp
Dim xKengenTbl()
Dim xKoushinDate
Dim xDate
Dim xKigen
Dim xKeikoku
    
    afHead_PwCheck = False
    
On Error Resume Next
    
    'M_ﾕｰｻﾞ権限よりﾃﾞｰﾀ取得
    xSql = "select M_ﾕｰｻﾞ権限.ﾊﾟｽﾜｰﾄﾞ期限,M_ﾕｰｻﾞ権限.ﾊﾟｽﾜｰﾄﾞ期限警告,更新日付"
    xSql = xSql & " from M_ﾕｰｻﾞ権限"
    xSql = xSql & " where M_ﾕｰｻﾞ権限.企業CD = " & Session("ComCd") 
    xSql = xSql & " and M_ﾕｰｻﾞ権限.ﾕｰｻﾞID = '" &  Session("LogonID") & "'"
    xSql = xSql & " and M_ﾕｰｻﾞ権限.ﾊﾟｽﾜｰﾄﾞ区分 = 0 "
    'SQL実行
    Select Case cfMkArraySearchData(xSql, xTemp, xKengenTbl, False)
    Case SQL_SUCCESS
        xKigen = CInt(xKengenTbl(0,0))
        xKeikoku = CInt(xKengenTbl(1,0))
        xKoushinDate=xKengenTbl(2,0)
    Case SQL_DATA_NONE 'データ無し
        afHead_PwCheck = true
        Exit Function
    Case SQL_NG        '異常終了
        Call asTopErrorHTML(99)
        Call csOutputLogTxt(err.number, "afHead_PwCheck(head.asp):" & err.Description & "【SQL】" & xSql, "Error","top")
        Exit Function
    End Select
    
    'システム日付取得
    xSysDate = left(cfSetDatetime(),10) 
    
    If xKoushinDate = "" Or isnull(xKoushinDate) Then
        xDate = 0
    Else
        xDate = DateDiff("d", xSysDate, format(dateadd("d",xKigen,left(xKoushinDate,10)),"yyyy/mm/dd"))
    End If
    
    If xDate <= 0 Then
        '有効期限切れ
        apstrHead_Onload = "asjHead_SubWinOpen();"      
        apstrHead_PwMsg = "パスワードの有効期限が過ぎています。パスワードを変更してください。"
    Else
        apstrHead_Onload = ""
        '期限切れ警告
        If xDate <= xKeikoku Then
            apstrHead_PwMsg = xDate & "日後にパスワードの有効期限が切れます。会員様個人情報からパスワードを変更してください"
        Else
            apstrHead_PwMsg = ""
        End If
    End If
    
    afHead_PwCheck = True
    
End Function



Sub asHead_EditHtml()
'************************************************************************
'*  関数名      : Sub asHead_EditHtml()
'*  機能概要    : 画面表示
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 9.8.28   新規作成（ポータル再作成） by 大庭
'************************************************************************

If apstrHead_FrameFlag = "1" Then
%>
<html>
<head>
<meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
<meta NAME="GENERATOR" Content="Microsoft Visual Studio 6.0">
<%  If Not cfEqDeviceType(G_CON_DEVICE_PC) Then 'ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末 %>
<link rel="StyleSheet" type="text/css" href="../portal/common/ss_portal_tablet.css">
<%  Else 'PC端末 %>
<link rel="StyleSheet" type="text/css" href="<%=PORTAL_STYLESHEET%>">
<%  End If %>
<style type="text/css">
<!-- body {
    BACKGROUND-IMAGE: url("../top/images/imgTopBack.gif");
     background-repeat: no-repeat;
     background-position-x: center  
    } 
-->
</style>
<script language="JavaScript">
<!--
//ブラウザの戻るボタンを無効化
history.forward();
//-->
</script>
<%
    Call asHead_Javascript()
%>
</head>
<body onload="<%=apstrHead_Onload%>" onunload="asjHead_SubWinClose()">
<%
End If
%>


<% If Not cfEqDeviceType(G_CON_DEVICE_PC) Then
    '▼ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼%>

<table width="1000px" height="100%" cellspacing="0" cellpadding="0" border="0" align="center">
<tr height="100%">
    <td colspan="3" valign="middle" align="center">
        <font style="font-size:18pt" color="red"><b><%=apstrHead_ComName%></b></font>
    </td>
</tr>
<tr>
    <td width="120px"></td>
    <td valign="center" align="center">
        <font color="gray" style="font-size:12pt"><b><%=apstrHead_PwMsg%></b></font>
    </td>
    <td width="190px"></td>
</tr>
</table>
<div id="idLogo" align="left" style="position:absolute; width:100px; z-index:2; top:20px">
    <img src="../top/images/imgAspitLogo.gif" WIDTH="120" HEIGHT="44">
</div>
<div id="idCatch" align="right" style="position:absolute; width:1000px; z-index:2; top:5px;">
    <img src="../top/images/imgTopCatch.gif" WIDTH="182" HEIGHT="70">
</div>
<% Else
    '▼PCﾛｸﾞｵﾝ時▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼▼%>
<table width="100%" height="100%">  
<tr>
    <td valign="center" align="center">
        <font style="font-size:12pt" color="red"><b><%=apstrHead_ComName%></b></font>
    </td>
</tr>       
<tr>
    <td valign="center" align="center">
        <font color="gray"><b><%=apstrHead_PwMsg%></b></font>
    </td>       
</tr>
</table>
<div id="idLogo" style="position:absolute; width:100px; z-index:2; left:30px;top:20px">
    <img src="../top/images/imgAspitLogo.gif" WIDTH="120" HEIGHT="44">
</div>
<div id="idCatch" style="position:absolute; width:100px; z-index:2; right:10px;top:5px">
    <img src="../top/images/imgTopCatch.gif" WIDTH="182" HEIGHT="70">
</div>
<% End If %>
<form method="post" action="../top/pop_pwhenkou.asp" name="frmPwHenkou" target="subWinHead_Pw">
    <input type="hidden" name="hidPopPwFlg" value="<%=apstrHead_Onload%>">
</form>
<% If apstrHead_FrameFlag = "1" Then %>
</body>
</html>
<% End If %>
<%
End Sub




Sub asHead_Javascript()
'************************************************************************
'*  関数名      : Sub asHead_Javascript()
'*  機能概要    : JavascriptのHtmlを出力する
'*  引数        : なし
'*  備考        :
'*  更新履歴    : Rev 12.2.16 新規作成 by 鈴木
'************************************************************************
%>
<script language="JavaScript">
<!--
var subWinHead_Pw;
function asjHead_SubWinOpen()
{
    asjHead_SubWinClose();
    var option

    <%If Not cfEqDeviceType(G_CON_DEVICE_PC) Then%>
    //ﾀﾌﾞﾚｯﾄ・ｽﾏｰﾄﾌｫﾝ端末
    option = 'width=980,height=240,'
    <%Else%>
    //PC端末
    option = 'width=470,height=240,top=200,left=280,'
    <%End If%>

    option = option + 'toolbar=no,menubar=no,scrollbar=no,'
    option = option + 'status=no,location=no,resizable=no'

    subWinHead_Pw = window.open('','subWinHead_Pw',option);
    document.frmPwHenkou.submit();
}

function asjHead_SubWinClose()
{
    if (subWinHead_Pw!=null){
        if (subWinHead_Pw.closed != true) {
            subWinHead_Pw.close();
        }
    }
}

//-->
</script>
<%
End Sub
%>
