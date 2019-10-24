<%Option Explicit%>
<%Response.Buffer = True%>
<%
Response.Charset = "Shift_JIS"
'************************************************************************
' INCLUDE 
'************************************************************************
%>
<!--#INCLUDE FILE="../food/common_t/include_core.asp"-->        <% '共通的な一括INCLUDE %>

<!DOCTYPE html>
<html>
<head>
    <meta HTTP-EQUIV="Content-Type" Content="text/html; charset=x-sjis">
    <meta http-equiv="Pragma" content="no-cache">
    <meta http-equiv="Cache-Control" content="no-cache">
    <meta http-equiv="Expires" content="0">
    <title>CXD NEXT ログオンテスト</title>
</head>
<body>
    <form method="post" action="<%= LOAD_MAPPATH_2 %>/api/auth/ssoFromCxdNext" name="frmLogin">
        <table border="5">
        <tr>
            <td>
                CXDネクスト顧客CD（CCODE）
            </td>
            <td>
                <input type="text" name="CCODE" value="" />
            </td>
        </tr>
        <tr>
            <td>
                CXDネクスト店舗CD（SCODE）
            </td>
            <td>
                <input type="text" name="SCODE" value="" />
            </td>
        </tr>
        <tr>
            <td colspan="2">
                <input type="submit" value="submit()してログオンする" />
            </td>
        </tr>
        </table>
    </form>
    
    <table border="5">
    <tr>
        <td colspan="5">
            準備済みの組み合わせ
        </td>
    </tr>
    <tr>
        <td>
            CXDネクスト顧客CD（CCODE）
        </td>
        <td>
            CXDネクスト店舗CD（SCODE）
        </td>
        <td>
            企業CD
        </td>
        <td>
            ﾕｰｻﾞID
        </td>
        <td>
            ﾕｰｻﾞ名
        </td>
    </tr>
    <tr>
        <td>
            hon0000
        </td>
        <td>
            A1
        </td>
        <td>
            44600000
        </td>
        <td>
            44600000
        </td>
        <td>
            試行企業吉村0本部ユーザ
        </td>
    </tr>
    <tr>
        <td rowspan="2">
            ten2222
        </td>
        <td rowspan="2">
            B222
        </td>
        <td>
            44600000
        </td>
        <td>
            44602222
        </td>
        <td>
            試行企業吉村2店舗ユーザ
        </td>
    </tr>
    <tr>
        <td>
            44600000
        </td>
        <td>
            44602223
        </td>
        <td>
            試行企業吉村2店舗ユーザ2
        </td>
    </tr>
    <tr>
        <td>
            ten2224
        </td>
        <td>
            C444
        </td>
        <td>
            44600000
        </td>
        <td>
            44602224
        </td>
        <td>
            壱弐参肆伍陸質捌玖拾壱弐参肆伍陸質捌玖廿壱弐参肆伍陸質捌玖■壱弐参肆伍陸質捌玖◆壱弐参肆伍陸質捌玖■壱弐参肆伍陸質捌玖拾壱弐参肆伍陸質捌玖廿壱弐参肆伍陸質捌玖■壱弐参肆伍陸質捌玖◆壱弐参肆伍陸質捌玖■壱弐参肆伍陸質捌玖拾壱弐参肆伍陸質捌玖廿壱弐参肆伍陸質捌玖■壱弐参肆伍陸質捌玖◆壱弐参肆伍陸質捌玖■壱弐参肆伍陸質捌玖拾壱弐参肆伍陸質捌玖廿壱弐参肆伍陸質捌玖■壱弐参肆伍陸質捌玖◆壱弐参肆伍陸質捌玖■壱弐参肆伍陸質捌玖拾壱弐参肆伍陸質捌玖廿壱弐参肆伍陸質捌玖■壱弐参肆伍陸質捌玖◆壱弐参肆伍陸質捌玖■壱弐参?
        </td>
    </tr>
    <tr>
        <td>
            ten2223
        </td>
        <td>
            D555
        </td>
        <td>
            44600000
        </td>
        <td>
            44602233
        </td>
        <td>
            試行企業吉村13店舗ユーザ
        </td>
    </tr>
    </table>
</body>
</html>
