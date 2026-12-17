# Fórmulas por célula

Dados simulados de 2025. Consulte a explicação de cada família de fórmulas no [guia de estudos](Guia_de_Estudos.md). Este inventário usa a sintaxe local do Excel para Windows em português brasileiro.

## Dashboard

~~~excel
N4    =SE(CONT.SES('Base de Dados'!S6:S41;"Revisar")>0;"Atenção! Revise os registros da base.";"Desvios em relação ao orçamento do período")
B7    ='Análise de Desvios'!D7/1000000
H7    ='Análise de Desvios'!D12/1000000
N7    ='Análise de Desvios'!D13/1000000
T7    ='Análise de Desvios'!D14
B8    ='Análise de Desvios'!E7/1000000
H8    ='Análise de Desvios'!E12/1000000
N8    ='Análise de Desvios'!E13/1000000
T8    ='Análise de Desvios'!E14
B39   ='Análise de Desvios'!B37
C39   ='Análise de Desvios'!C37
B40   ='Análise de Desvios'!B38
C40   ='Análise de Desvios'!C38
B41   ='Análise de Desvios'!B39
C41   ='Análise de Desvios'!C39
B42   ='Análise de Desvios'!B40
C42   ='Análise de Desvios'!C40
B43   ='Análise de Desvios'!B41
C43   ='Análise de Desvios'!C41
B44   ='Análise de Desvios'!B42
C44   ='Análise de Desvios'!C42
B45   ='Análise de Desvios'!B43
C45   ='Análise de Desvios'!C43
B46   ='Análise de Desvios'!B44
C46   ='Análise de Desvios'!C44
~~~

## Análise de Desvios

~~~excel
C4    =Dashboard!C4
E4    =Dashboard!I4
C7    =PROCV($C$4;Orçamento!$B$22:$M$26;4;FALSO)
D7    =PROCV($C$4;'DRE Gerencial Simplificada'!$B$22:$M$26;4;FALSO)
E7    =D7-C7
F7    =SE(C7<=0;"n.d.";(D7-C7)/C7)
G7    =E7
H7    =SE(G7="n.d.";"n.d.";SE(G7>0;"Favorável";SE(G7<0;"Desfavorável";"Em linha")))
I7    =SE(C7<=0;"n.d.";D7/C7)
C8    =PROCV($C$4;Orçamento!$B$22:$M$26;5;FALSO)
D8    =PROCV($C$4;'DRE Gerencial Simplificada'!$B$22:$M$26;5;FALSO)
E8    =D8-C8
F8    =SE(C8<=0;"n.d.";(D8-C8)/C8)
G8    =-E8
H8    =SE(G8="n.d.";"n.d.";SE(G8>0;"Favorável";SE(G8<0;"Desfavorável";"Em linha")))
C9    =PROCV($C$4;Orçamento!$B$22:$M$26;6;FALSO)
D9    =PROCV($C$4;'DRE Gerencial Simplificada'!$B$22:$M$26;6;FALSO)
E9    =D9-C9
F9    =SE(C9<=0;"n.d.";(D9-C9)/C9)
G9    =-E9
H9    =SE(G9="n.d.";"n.d.";SE(G9>0;"Favorável";SE(G9<0;"Desfavorável";"Em linha")))
C10   =PROCV($C$4;Orçamento!$B$22:$M$26;7;FALSO)
D10   =PROCV($C$4;'DRE Gerencial Simplificada'!$B$22:$M$26;7;FALSO)
E10   =D10-C10
F10   =SE(C10<=0;"n.d.";(D10-C10)/C10)
G10   =-E10
H10   =SE(G10="n.d.";"n.d.";SE(G10>0;"Favorável";SE(G10<0;"Desfavorável";"Em linha")))
C11   =PROCV($C$4;Orçamento!$B$22:$M$26;8;FALSO)
D11   =PROCV($C$4;'DRE Gerencial Simplificada'!$B$22:$M$26;8;FALSO)
E11   =D11-C11
F11   =SE(C11<=0;"n.d.";(D11-C11)/C11)
G11   =-E11
H11   =SE(G11="n.d.";"n.d.";SE(G11>0;"Favorável";SE(G11<0;"Desfavorável";"Em linha")))
C12   =PROCV($C$4;Orçamento!$B$22:$M$26;9;FALSO)
D12   =PROCV($C$4;'DRE Gerencial Simplificada'!$B$22:$M$26;9;FALSO)
E12   =D12-C12
F12   =SE(C12<=0;"n.d.";(D12-C12)/C12)
G12   =-E12
H12   =SE(G12="n.d.";"n.d.";SE(G12>0;"Favorável";SE(G12<0;"Desfavorável";"Em linha")))
C13   =PROCV($C$4;Orçamento!$B$22:$M$26;10;FALSO)
D13   =PROCV($C$4;'DRE Gerencial Simplificada'!$B$22:$M$26;10;FALSO)
E13   =D13-C13
F13   =SE(C13<=0;"n.d.";(D13-C13)/C13)
G13   =E13
H13   =SE(G13="n.d.";"n.d.";SE(G13>0;"Favorável";SE(G13<0;"Desfavorável";"Em linha")))
I13   =SE(C13<=0;"n.d.";D13/C13)
C14   =PROCV($C$4;Orçamento!$B$22:$M$26;11;FALSO)
D14   =PROCV($C$4;'DRE Gerencial Simplificada'!$B$22:$M$26;11;FALSO)
E14   =SE(OU(C7=0;D7=0);"n.d.";(D14-C14)*100)
H14   =SE(E14="n.d.";"n.d.";SE(E14>0;"Favorável";SE(E14<0;"Desfavorável";"Em linha")))
C15   =PROCV($C$4;Orçamento!$B$22:$M$26;3;FALSO)
D15   =PROCV($C$4;'DRE Gerencial Simplificada'!$B$22:$M$26;3;FALSO)
E15   =D15-C15
F15   =SE(C15<=0;"n.d.";(D15-C15)/C15)
H15   =SE(E15="n.d.";"n.d.";SE(E15>0;"Favorável";SE(E15<0;"Desfavorável";"Em linha")))
I15   =SE(C15<=0;"n.d.";D15/C15)
C16   =PROCV($C$4;Orçamento!$B$22:$M$26;12;FALSO)
D16   =PROCV($C$4;'DRE Gerencial Simplificada'!$B$22:$M$26;12;FALSO)
E16   =SE(OU(C15=0;D15=0);"n.d.";D16-C16)
F16   =SE(OU(C15=0;D15=0;C16=0);"n.d.";E16/C16)
C21   =SOMASES('Base de Dados'!$H$6:$H$41;'Base de Dados'!$E$6:$E$41;$B21;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))
D21   =SOMASES('Base de Dados'!$I$6:$I$41;'Base de Dados'!$E$6:$E$41;$B21;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))
E21   =SE($D$24=0;"n.d.";D21/$D$24)
F21   =SOMASES('Base de Dados'!$J$6:$J$41;'Base de Dados'!$E$6:$E$41;$B21;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))+SOMASES('Base de Dados'!$L$6:$L$41;'Base de Dados'!$E$6:$E$41;$B21;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))+SOMASES('Base de Dados'!$N$6:$N$41;'Base de Dados'!$E$6:$E$41;$B21;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))+SOMASES('Base de Dados'!$P$6:$P$41;'Base de Dados'!$E$6:$E$41;$B21;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))
G21   =SOMASES('Base de Dados'!$K$6:$K$41;'Base de Dados'!$E$6:$E$41;$B21;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))+SOMASES('Base de Dados'!$M$6:$M$41;'Base de Dados'!$E$6:$E$41;$B21;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))+SOMASES('Base de Dados'!$O$6:$O$41;'Base de Dados'!$E$6:$E$41;$B21;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))+SOMASES('Base de Dados'!$Q$6:$Q$41;'Base de Dados'!$E$6:$E$41;$B21;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))
H21   =C21-F21
I21   =D21-G21
J21   =I21-H21
K21   =SE(D21=0;"n.d.";I21/D21)
C22   =SOMASES('Base de Dados'!$H$6:$H$41;'Base de Dados'!$E$6:$E$41;$B22;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))
D22   =SOMASES('Base de Dados'!$I$6:$I$41;'Base de Dados'!$E$6:$E$41;$B22;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))
E22   =SE($D$24=0;"n.d.";D22/$D$24)
F22   =SOMASES('Base de Dados'!$J$6:$J$41;'Base de Dados'!$E$6:$E$41;$B22;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))+SOMASES('Base de Dados'!$L$6:$L$41;'Base de Dados'!$E$6:$E$41;$B22;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))+SOMASES('Base de Dados'!$N$6:$N$41;'Base de Dados'!$E$6:$E$41;$B22;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))+SOMASES('Base de Dados'!$P$6:$P$41;'Base de Dados'!$E$6:$E$41;$B22;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))
G22   =SOMASES('Base de Dados'!$K$6:$K$41;'Base de Dados'!$E$6:$E$41;$B22;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))+SOMASES('Base de Dados'!$M$6:$M$41;'Base de Dados'!$E$6:$E$41;$B22;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))+SOMASES('Base de Dados'!$O$6:$O$41;'Base de Dados'!$E$6:$E$41;$B22;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))+SOMASES('Base de Dados'!$Q$6:$Q$41;'Base de Dados'!$E$6:$E$41;$B22;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))
H22   =C22-F22
I22   =D22-G22
J22   =I22-H22
K22   =SE(D22=0;"n.d.";I22/D22)
C23   =SOMASES('Base de Dados'!$H$6:$H$41;'Base de Dados'!$E$6:$E$41;$B23;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))
D23   =SOMASES('Base de Dados'!$I$6:$I$41;'Base de Dados'!$E$6:$E$41;$B23;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))
E23   =SE($D$24=0;"n.d.";D23/$D$24)
F23   =SOMASES('Base de Dados'!$J$6:$J$41;'Base de Dados'!$E$6:$E$41;$B23;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))+SOMASES('Base de Dados'!$L$6:$L$41;'Base de Dados'!$E$6:$E$41;$B23;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))+SOMASES('Base de Dados'!$N$6:$N$41;'Base de Dados'!$E$6:$E$41;$B23;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))+SOMASES('Base de Dados'!$P$6:$P$41;'Base de Dados'!$E$6:$E$41;$B23;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))
G23   =SOMASES('Base de Dados'!$K$6:$K$41;'Base de Dados'!$E$6:$E$41;$B23;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))+SOMASES('Base de Dados'!$M$6:$M$41;'Base de Dados'!$E$6:$E$41;$B23;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))+SOMASES('Base de Dados'!$O$6:$O$41;'Base de Dados'!$E$6:$E$41;$B23;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))+SOMASES('Base de Dados'!$Q$6:$Q$41;'Base de Dados'!$E$6:$E$41;$B23;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))
H23   =C23-F23
I23   =D23-G23
J23   =I23-H23
K23   =SE(D23=0;"n.d.";I23/D23)
C24   =SOMA(C21:C23)
D24   =SOMA(D21:D23)
E24   =SE($D$24=0;"n.d.";D24/$D$24)
F24   =SOMA(F21:F23)
G24   =SOMA(G21:G23)
H24   =C24-F24
I24   =D24-G24
J24   =I24-H24
K24   =SE(D24=0;"n.d.";I24/D24)
B29   =B21
C29   =SOMASES('Base de Dados'!$F$6:$F$41;'Base de Dados'!$E$6:$E$41;$B29;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))
D29   =SOMASES('Base de Dados'!$G$6:$G$41;'Base de Dados'!$E$6:$E$41;$B29;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))
E29   =SE(C29=0;"n.d.";C21/C29)
F29   =SE(D29=0;"n.d.";D21/D29)
G29   =SE(C29=0;"n.d.";(D29-C29)*E29)
H29   =SE(C29=0;"n.d.";D21-D29*E29)
I29   =D21-C21
J29   =SE(C21=0;"n.d.";D21/C21)
K29   =SE(C29=0;"n.d.";ARRED(I29-G29-H29;2))
B30   =B22
C30   =SOMASES('Base de Dados'!$F$6:$F$41;'Base de Dados'!$E$6:$E$41;$B30;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))
D30   =SOMASES('Base de Dados'!$G$6:$G$41;'Base de Dados'!$E$6:$E$41;$B30;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))
E30   =SE(C30=0;"n.d.";C22/C30)
F30   =SE(D30=0;"n.d.";D22/D30)
G30   =SE(C30=0;"n.d.";(D30-C30)*E30)
H30   =SE(C30=0;"n.d.";D22-D30*E30)
I30   =D22-C22
J30   =SE(C22=0;"n.d.";D22/C22)
K30   =SE(C30=0;"n.d.";ARRED(I30-G30-H30;2))
B31   =B23
C31   =SOMASES('Base de Dados'!$F$6:$F$41;'Base de Dados'!$E$6:$E$41;$B31;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))
D31   =SOMASES('Base de Dados'!$G$6:$G$41;'Base de Dados'!$E$6:$E$41;$B31;'Base de Dados'!$D$6:$D$41;SE(Dashboard!$C$4="Ano";"*";Dashboard!$C$4))
E31   =SE(C31=0;"n.d.";C23/C31)
F31   =SE(D31=0;"n.d.";D23/D31)
G31   =SE(C31=0;"n.d.";(D31-C31)*E31)
H31   =SE(C31=0;"n.d.";D23-D31*E31)
I31   =D23-C23
J31   =SE(C23=0;"n.d.";D23/C23)
K31   =SE(C31=0;"n.d.";ARRED(I31-G31-H31;2))
B32   =B24
C32   =SOMA(C29:C31)
D32   =SOMA(D29:D31)
E32   =SE(C32=0;"n.d.";C24/C32)
F32   =SE(D32=0;"n.d.";D24/D32)
G32   =SOMA(G29:G31)
H32   =SOMA(H29:H31)
I32   =D24-C24
J32   =SE(C24=0;"n.d.";D24/C24)
K32   =SE(C32=0;"n.d.";ARRED(I32-G32-H32;2))
C38   =C13/1000000
F38   =D8/1000000
H38   =B21
I38   =D21/1000000
C39   =G7/1000000
F39   =D9/1000000
H39   =B22
I39   =D22/1000000
C40   =G8/1000000
F40   =D10/1000000
H40   =B23
I40   =D23/1000000
C41   =G9/1000000
F41   =D11/1000000
C42   =G10/1000000
C43   =G11/1000000
C44   =D13/1000000
C45   =ARRED((SOMA(C38:C43)-C44)*1000000;2)
B49   ='DRE Gerencial Simplificada'!B30
C49   ='DRE Gerencial Simplificada'!E30/1000000
D49   ='DRE Gerencial Simplificada'!F30/1000000
E49   ='DRE Gerencial Simplificada'!H30/1000000
F49   ='DRE Gerencial Simplificada'!I30/1000000
B50   ='DRE Gerencial Simplificada'!B31
C50   ='DRE Gerencial Simplificada'!E31/1000000
D50   ='DRE Gerencial Simplificada'!F31/1000000
E50   ='DRE Gerencial Simplificada'!H31/1000000
F50   ='DRE Gerencial Simplificada'!I31/1000000
B51   ='DRE Gerencial Simplificada'!B32
C51   ='DRE Gerencial Simplificada'!E32/1000000
D51   ='DRE Gerencial Simplificada'!F32/1000000
E51   ='DRE Gerencial Simplificada'!H32/1000000
F51   ='DRE Gerencial Simplificada'!I32/1000000
B52   ='DRE Gerencial Simplificada'!B33
C52   ='DRE Gerencial Simplificada'!E33/1000000
D52   ='DRE Gerencial Simplificada'!F33/1000000
E52   ='DRE Gerencial Simplificada'!H33/1000000
F52   ='DRE Gerencial Simplificada'!I33/1000000
B53   ='DRE Gerencial Simplificada'!B34
C53   ='DRE Gerencial Simplificada'!E34/1000000
D53   ='DRE Gerencial Simplificada'!F34/1000000
E53   ='DRE Gerencial Simplificada'!H34/1000000
F53   ='DRE Gerencial Simplificada'!I34/1000000
B54   ='DRE Gerencial Simplificada'!B35
C54   ='DRE Gerencial Simplificada'!E35/1000000
D54   ='DRE Gerencial Simplificada'!F35/1000000
E54   ='DRE Gerencial Simplificada'!H35/1000000
F54   ='DRE Gerencial Simplificada'!I35/1000000
B55   ='DRE Gerencial Simplificada'!B36
C55   ='DRE Gerencial Simplificada'!E36/1000000
D55   ='DRE Gerencial Simplificada'!F36/1000000
E55   ='DRE Gerencial Simplificada'!H36/1000000
F55   ='DRE Gerencial Simplificada'!I36/1000000
B56   ='DRE Gerencial Simplificada'!B37
C56   ='DRE Gerencial Simplificada'!E37/1000000
D56   ='DRE Gerencial Simplificada'!F37/1000000
E56   ='DRE Gerencial Simplificada'!H37/1000000
F56   ='DRE Gerencial Simplificada'!I37/1000000
B57   ='DRE Gerencial Simplificada'!B38
C57   ='DRE Gerencial Simplificada'!E38/1000000
D57   ='DRE Gerencial Simplificada'!F38/1000000
E57   ='DRE Gerencial Simplificada'!H38/1000000
F57   ='DRE Gerencial Simplificada'!I38/1000000
B58   ='DRE Gerencial Simplificada'!B39
C58   ='DRE Gerencial Simplificada'!E39/1000000
D58   ='DRE Gerencial Simplificada'!F39/1000000
E58   ='DRE Gerencial Simplificada'!H39/1000000
F58   ='DRE Gerencial Simplificada'!I39/1000000
B59   ='DRE Gerencial Simplificada'!B40
C59   ='DRE Gerencial Simplificada'!E40/1000000
D59   ='DRE Gerencial Simplificada'!F40/1000000
E59   ='DRE Gerencial Simplificada'!H40/1000000
F59   ='DRE Gerencial Simplificada'!I40/1000000
B60   ='DRE Gerencial Simplificada'!B41
C60   ='DRE Gerencial Simplificada'!E41/1000000
D60   ='DRE Gerencial Simplificada'!F41/1000000
E60   ='DRE Gerencial Simplificada'!H41/1000000
F60   ='DRE Gerencial Simplificada'!I41/1000000
~~~

## DRE Gerencial Simplificada

~~~excel
D4    =Dashboard!I4
B7    ='Dicionário de Dados'!C25
C7    ='Dicionário de Dados'!D25
D7    =SOMASES('Base de Dados'!$G$6:$G$41;'Base de Dados'!$C$6:$C$41;$B7;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E7    =SOMASES('Base de Dados'!$I$6:$I$41;'Base de Dados'!$C$6:$C$41;$B7;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F7    =SOMASES('Base de Dados'!$K$6:$K$41;'Base de Dados'!$C$6:$C$41;$B7;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G7    =SOMASES('Base de Dados'!$M$6:$M$41;'Base de Dados'!$C$6:$C$41;$B7;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H7    =SOMASES('Base de Dados'!$O$6:$O$41;'Base de Dados'!$C$6:$C$41;$B7;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I7    =SOMASES('Base de Dados'!$Q$6:$Q$41;'Base de Dados'!$C$6:$C$41;$B7;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J7    =SOMA(F7:I7)
K7    =E7-J7
L7    =SE(E7=0;"n.d.";K7/E7)
M7    =SEERRO(E7/D7;"n.d.")
B8    ='Dicionário de Dados'!C26
C8    ='Dicionário de Dados'!D26
D8    =SOMASES('Base de Dados'!$G$6:$G$41;'Base de Dados'!$C$6:$C$41;$B8;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E8    =SOMASES('Base de Dados'!$I$6:$I$41;'Base de Dados'!$C$6:$C$41;$B8;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F8    =SOMASES('Base de Dados'!$K$6:$K$41;'Base de Dados'!$C$6:$C$41;$B8;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G8    =SOMASES('Base de Dados'!$M$6:$M$41;'Base de Dados'!$C$6:$C$41;$B8;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H8    =SOMASES('Base de Dados'!$O$6:$O$41;'Base de Dados'!$C$6:$C$41;$B8;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I8    =SOMASES('Base de Dados'!$Q$6:$Q$41;'Base de Dados'!$C$6:$C$41;$B8;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J8    =SOMA(F8:I8)
K8    =E8-J8
L8    =SE(E8=0;"n.d.";K8/E8)
M8    =SEERRO(E8/D8;"n.d.")
B9    ='Dicionário de Dados'!C27
C9    ='Dicionário de Dados'!D27
D9    =SOMASES('Base de Dados'!$G$6:$G$41;'Base de Dados'!$C$6:$C$41;$B9;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E9    =SOMASES('Base de Dados'!$I$6:$I$41;'Base de Dados'!$C$6:$C$41;$B9;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F9    =SOMASES('Base de Dados'!$K$6:$K$41;'Base de Dados'!$C$6:$C$41;$B9;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G9    =SOMASES('Base de Dados'!$M$6:$M$41;'Base de Dados'!$C$6:$C$41;$B9;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H9    =SOMASES('Base de Dados'!$O$6:$O$41;'Base de Dados'!$C$6:$C$41;$B9;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I9    =SOMASES('Base de Dados'!$Q$6:$Q$41;'Base de Dados'!$C$6:$C$41;$B9;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J9    =SOMA(F9:I9)
K9    =E9-J9
L9    =SE(E9=0;"n.d.";K9/E9)
M9    =SEERRO(E9/D9;"n.d.")
B10   ='Dicionário de Dados'!C28
C10   ='Dicionário de Dados'!D28
D10   =SOMASES('Base de Dados'!$G$6:$G$41;'Base de Dados'!$C$6:$C$41;$B10;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E10   =SOMASES('Base de Dados'!$I$6:$I$41;'Base de Dados'!$C$6:$C$41;$B10;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F10   =SOMASES('Base de Dados'!$K$6:$K$41;'Base de Dados'!$C$6:$C$41;$B10;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G10   =SOMASES('Base de Dados'!$M$6:$M$41;'Base de Dados'!$C$6:$C$41;$B10;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H10   =SOMASES('Base de Dados'!$O$6:$O$41;'Base de Dados'!$C$6:$C$41;$B10;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I10   =SOMASES('Base de Dados'!$Q$6:$Q$41;'Base de Dados'!$C$6:$C$41;$B10;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J10   =SOMA(F10:I10)
K10   =E10-J10
L10   =SE(E10=0;"n.d.";K10/E10)
M10   =SEERRO(E10/D10;"n.d.")
B11   ='Dicionário de Dados'!C29
C11   ='Dicionário de Dados'!D29
D11   =SOMASES('Base de Dados'!$G$6:$G$41;'Base de Dados'!$C$6:$C$41;$B11;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E11   =SOMASES('Base de Dados'!$I$6:$I$41;'Base de Dados'!$C$6:$C$41;$B11;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F11   =SOMASES('Base de Dados'!$K$6:$K$41;'Base de Dados'!$C$6:$C$41;$B11;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G11   =SOMASES('Base de Dados'!$M$6:$M$41;'Base de Dados'!$C$6:$C$41;$B11;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H11   =SOMASES('Base de Dados'!$O$6:$O$41;'Base de Dados'!$C$6:$C$41;$B11;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I11   =SOMASES('Base de Dados'!$Q$6:$Q$41;'Base de Dados'!$C$6:$C$41;$B11;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J11   =SOMA(F11:I11)
K11   =E11-J11
L11   =SE(E11=0;"n.d.";K11/E11)
M11   =SEERRO(E11/D11;"n.d.")
B12   ='Dicionário de Dados'!C30
C12   ='Dicionário de Dados'!D30
D12   =SOMASES('Base de Dados'!$G$6:$G$41;'Base de Dados'!$C$6:$C$41;$B12;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E12   =SOMASES('Base de Dados'!$I$6:$I$41;'Base de Dados'!$C$6:$C$41;$B12;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F12   =SOMASES('Base de Dados'!$K$6:$K$41;'Base de Dados'!$C$6:$C$41;$B12;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G12   =SOMASES('Base de Dados'!$M$6:$M$41;'Base de Dados'!$C$6:$C$41;$B12;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H12   =SOMASES('Base de Dados'!$O$6:$O$41;'Base de Dados'!$C$6:$C$41;$B12;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I12   =SOMASES('Base de Dados'!$Q$6:$Q$41;'Base de Dados'!$C$6:$C$41;$B12;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J12   =SOMA(F12:I12)
K12   =E12-J12
L12   =SE(E12=0;"n.d.";K12/E12)
M12   =SEERRO(E12/D12;"n.d.")
B13   ='Dicionário de Dados'!C31
C13   ='Dicionário de Dados'!D31
D13   =SOMASES('Base de Dados'!$G$6:$G$41;'Base de Dados'!$C$6:$C$41;$B13;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E13   =SOMASES('Base de Dados'!$I$6:$I$41;'Base de Dados'!$C$6:$C$41;$B13;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F13   =SOMASES('Base de Dados'!$K$6:$K$41;'Base de Dados'!$C$6:$C$41;$B13;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G13   =SOMASES('Base de Dados'!$M$6:$M$41;'Base de Dados'!$C$6:$C$41;$B13;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H13   =SOMASES('Base de Dados'!$O$6:$O$41;'Base de Dados'!$C$6:$C$41;$B13;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I13   =SOMASES('Base de Dados'!$Q$6:$Q$41;'Base de Dados'!$C$6:$C$41;$B13;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J13   =SOMA(F13:I13)
K13   =E13-J13
L13   =SE(E13=0;"n.d.";K13/E13)
M13   =SEERRO(E13/D13;"n.d.")
B14   ='Dicionário de Dados'!C32
C14   ='Dicionário de Dados'!D32
D14   =SOMASES('Base de Dados'!$G$6:$G$41;'Base de Dados'!$C$6:$C$41;$B14;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E14   =SOMASES('Base de Dados'!$I$6:$I$41;'Base de Dados'!$C$6:$C$41;$B14;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F14   =SOMASES('Base de Dados'!$K$6:$K$41;'Base de Dados'!$C$6:$C$41;$B14;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G14   =SOMASES('Base de Dados'!$M$6:$M$41;'Base de Dados'!$C$6:$C$41;$B14;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H14   =SOMASES('Base de Dados'!$O$6:$O$41;'Base de Dados'!$C$6:$C$41;$B14;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I14   =SOMASES('Base de Dados'!$Q$6:$Q$41;'Base de Dados'!$C$6:$C$41;$B14;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J14   =SOMA(F14:I14)
K14   =E14-J14
L14   =SE(E14=0;"n.d.";K14/E14)
M14   =SEERRO(E14/D14;"n.d.")
B15   ='Dicionário de Dados'!C33
C15   ='Dicionário de Dados'!D33
D15   =SOMASES('Base de Dados'!$G$6:$G$41;'Base de Dados'!$C$6:$C$41;$B15;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E15   =SOMASES('Base de Dados'!$I$6:$I$41;'Base de Dados'!$C$6:$C$41;$B15;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F15   =SOMASES('Base de Dados'!$K$6:$K$41;'Base de Dados'!$C$6:$C$41;$B15;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G15   =SOMASES('Base de Dados'!$M$6:$M$41;'Base de Dados'!$C$6:$C$41;$B15;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H15   =SOMASES('Base de Dados'!$O$6:$O$41;'Base de Dados'!$C$6:$C$41;$B15;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I15   =SOMASES('Base de Dados'!$Q$6:$Q$41;'Base de Dados'!$C$6:$C$41;$B15;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J15   =SOMA(F15:I15)
K15   =E15-J15
L15   =SE(E15=0;"n.d.";K15/E15)
M15   =SEERRO(E15/D15;"n.d.")
B16   ='Dicionário de Dados'!C34
C16   ='Dicionário de Dados'!D34
D16   =SOMASES('Base de Dados'!$G$6:$G$41;'Base de Dados'!$C$6:$C$41;$B16;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E16   =SOMASES('Base de Dados'!$I$6:$I$41;'Base de Dados'!$C$6:$C$41;$B16;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F16   =SOMASES('Base de Dados'!$K$6:$K$41;'Base de Dados'!$C$6:$C$41;$B16;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G16   =SOMASES('Base de Dados'!$M$6:$M$41;'Base de Dados'!$C$6:$C$41;$B16;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H16   =SOMASES('Base de Dados'!$O$6:$O$41;'Base de Dados'!$C$6:$C$41;$B16;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I16   =SOMASES('Base de Dados'!$Q$6:$Q$41;'Base de Dados'!$C$6:$C$41;$B16;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J16   =SOMA(F16:I16)
K16   =E16-J16
L16   =SE(E16=0;"n.d.";K16/E16)
M16   =SEERRO(E16/D16;"n.d.")
B17   ='Dicionário de Dados'!C35
C17   ='Dicionário de Dados'!D35
D17   =SOMASES('Base de Dados'!$G$6:$G$41;'Base de Dados'!$C$6:$C$41;$B17;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E17   =SOMASES('Base de Dados'!$I$6:$I$41;'Base de Dados'!$C$6:$C$41;$B17;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F17   =SOMASES('Base de Dados'!$K$6:$K$41;'Base de Dados'!$C$6:$C$41;$B17;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G17   =SOMASES('Base de Dados'!$M$6:$M$41;'Base de Dados'!$C$6:$C$41;$B17;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H17   =SOMASES('Base de Dados'!$O$6:$O$41;'Base de Dados'!$C$6:$C$41;$B17;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I17   =SOMASES('Base de Dados'!$Q$6:$Q$41;'Base de Dados'!$C$6:$C$41;$B17;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J17   =SOMA(F17:I17)
K17   =E17-J17
L17   =SE(E17=0;"n.d.";K17/E17)
M17   =SEERRO(E17/D17;"n.d.")
B18   ='Dicionário de Dados'!C36
C18   ='Dicionário de Dados'!D36
D18   =SOMASES('Base de Dados'!$G$6:$G$41;'Base de Dados'!$C$6:$C$41;$B18;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E18   =SOMASES('Base de Dados'!$I$6:$I$41;'Base de Dados'!$C$6:$C$41;$B18;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F18   =SOMASES('Base de Dados'!$K$6:$K$41;'Base de Dados'!$C$6:$C$41;$B18;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G18   =SOMASES('Base de Dados'!$M$6:$M$41;'Base de Dados'!$C$6:$C$41;$B18;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H18   =SOMASES('Base de Dados'!$O$6:$O$41;'Base de Dados'!$C$6:$C$41;$B18;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I18   =SOMASES('Base de Dados'!$Q$6:$Q$41;'Base de Dados'!$C$6:$C$41;$B18;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J18   =SOMA(F18:I18)
K18   =E18-J18
L18   =SE(E18=0;"n.d.";K18/E18)
M18   =SEERRO(E18/D18;"n.d.")
D22   =SOMASES(D$7:D$18;$C$7:$C$18;$B22)
E22   =SOMASES(E$7:E$18;$C$7:$C$18;$B22)
F22   =SOMASES(F$7:F$18;$C$7:$C$18;$B22)
G22   =SOMASES(G$7:G$18;$C$7:$C$18;$B22)
H22   =SOMASES(H$7:H$18;$C$7:$C$18;$B22)
I22   =SOMASES(I$7:I$18;$C$7:$C$18;$B22)
J22   =SOMA(F22:I22)
K22   =E22-J22
L22   =SE(E22=0;"n.d.";K22/E22)
M22   =SEERRO(E22/D22;"n.d.")
D23   =SOMASES(D$7:D$18;$C$7:$C$18;$B23)
E23   =SOMASES(E$7:E$18;$C$7:$C$18;$B23)
F23   =SOMASES(F$7:F$18;$C$7:$C$18;$B23)
G23   =SOMASES(G$7:G$18;$C$7:$C$18;$B23)
H23   =SOMASES(H$7:H$18;$C$7:$C$18;$B23)
I23   =SOMASES(I$7:I$18;$C$7:$C$18;$B23)
J23   =SOMA(F23:I23)
K23   =E23-J23
L23   =SE(E23=0;"n.d.";K23/E23)
M23   =SEERRO(E23/D23;"n.d.")
D24   =SOMASES(D$7:D$18;$C$7:$C$18;$B24)
E24   =SOMASES(E$7:E$18;$C$7:$C$18;$B24)
F24   =SOMASES(F$7:F$18;$C$7:$C$18;$B24)
G24   =SOMASES(G$7:G$18;$C$7:$C$18;$B24)
H24   =SOMASES(H$7:H$18;$C$7:$C$18;$B24)
I24   =SOMASES(I$7:I$18;$C$7:$C$18;$B24)
J24   =SOMA(F24:I24)
K24   =E24-J24
L24   =SE(E24=0;"n.d.";K24/E24)
M24   =SEERRO(E24/D24;"n.d.")
D25   =SOMASES(D$7:D$18;$C$7:$C$18;$B25)
E25   =SOMASES(E$7:E$18;$C$7:$C$18;$B25)
F25   =SOMASES(F$7:F$18;$C$7:$C$18;$B25)
G25   =SOMASES(G$7:G$18;$C$7:$C$18;$B25)
H25   =SOMASES(H$7:H$18;$C$7:$C$18;$B25)
I25   =SOMASES(I$7:I$18;$C$7:$C$18;$B25)
J25   =SOMA(F25:I25)
K25   =E25-J25
L25   =SE(E25=0;"n.d.";K25/E25)
M25   =SEERRO(E25/D25;"n.d.")
D26   =SOMA(D7:D18)
E26   =SOMA(E7:E18)
F26   =SOMA(F7:F18)
G26   =SOMA(G7:G18)
H26   =SOMA(H7:H18)
I26   =SOMA(I7:I18)
J26   =SOMA(F26:I26)
K26   =E26-J26
L26   =SE(E26=0;"n.d.";K26/E26)
M26   =SEERRO(E26/D26;"n.d.")
B30   =B7
C30   =C7
D30   ="n.d."
E30   =Orçamento!E7
F30   =E7
G30   =SE(E30=0;"n.d.";F30/E30)
H30   =Orçamento!K7
I30   =K7
J30   =I30-H30
K30   =SOMA(H$30:H30)
L30   =SOMA(I$30:I30)
M30   =SE(K30<=0;"n.d.";L30/K30)
B31   =B8
C31   =C8
D31   =SE(E7<=0;"n.d.";(E8-E7)/E7)
E31   =Orçamento!E8
F31   =E8
G31   =SE(E31=0;"n.d.";F31/E31)
H31   =Orçamento!K8
I31   =K8
J31   =I31-H31
K31   =SOMA(H$30:H31)
L31   =SOMA(I$30:I31)
M31   =SE(K31<=0;"n.d.";L31/K31)
B32   =B9
C32   =C9
D32   =SE(E8<=0;"n.d.";(E9-E8)/E8)
E32   =Orçamento!E9
F32   =E9
G32   =SE(E32=0;"n.d.";F32/E32)
H32   =Orçamento!K9
I32   =K9
J32   =I32-H32
K32   =SOMA(H$30:H32)
L32   =SOMA(I$30:I32)
M32   =SE(K32<=0;"n.d.";L32/K32)
B33   =B10
C33   =C10
D33   =SE(E9<=0;"n.d.";(E10-E9)/E9)
E33   =Orçamento!E10
F33   =E10
G33   =SE(E33=0;"n.d.";F33/E33)
H33   =Orçamento!K10
I33   =K10
J33   =I33-H33
K33   =SOMA(H$30:H33)
L33   =SOMA(I$30:I33)
M33   =SE(K33<=0;"n.d.";L33/K33)
B34   =B11
C34   =C11
D34   =SE(E10<=0;"n.d.";(E11-E10)/E10)
E34   =Orçamento!E11
F34   =E11
G34   =SE(E34=0;"n.d.";F34/E34)
H34   =Orçamento!K11
I34   =K11
J34   =I34-H34
K34   =SOMA(H$30:H34)
L34   =SOMA(I$30:I34)
M34   =SE(K34<=0;"n.d.";L34/K34)
B35   =B12
C35   =C12
D35   =SE(E11<=0;"n.d.";(E12-E11)/E11)
E35   =Orçamento!E12
F35   =E12
G35   =SE(E35=0;"n.d.";F35/E35)
H35   =Orçamento!K12
I35   =K12
J35   =I35-H35
K35   =SOMA(H$30:H35)
L35   =SOMA(I$30:I35)
M35   =SE(K35<=0;"n.d.";L35/K35)
B36   =B13
C36   =C13
D36   =SE(E12<=0;"n.d.";(E13-E12)/E12)
E36   =Orçamento!E13
F36   =E13
G36   =SE(E36=0;"n.d.";F36/E36)
H36   =Orçamento!K13
I36   =K13
J36   =I36-H36
K36   =SOMA(H$30:H36)
L36   =SOMA(I$30:I36)
M36   =SE(K36<=0;"n.d.";L36/K36)
B37   =B14
C37   =C14
D37   =SE(E13<=0;"n.d.";(E14-E13)/E13)
E37   =Orçamento!E14
F37   =E14
G37   =SE(E37=0;"n.d.";F37/E37)
H37   =Orçamento!K14
I37   =K14
J37   =I37-H37
K37   =SOMA(H$30:H37)
L37   =SOMA(I$30:I37)
M37   =SE(K37<=0;"n.d.";L37/K37)
B38   =B15
C38   =C15
D38   =SE(E14<=0;"n.d.";(E15-E14)/E14)
E38   =Orçamento!E15
F38   =E15
G38   =SE(E38=0;"n.d.";F38/E38)
H38   =Orçamento!K15
I38   =K15
J38   =I38-H38
K38   =SOMA(H$30:H38)
L38   =SOMA(I$30:I38)
M38   =SE(K38<=0;"n.d.";L38/K38)
B39   =B16
C39   =C16
D39   =SE(E15<=0;"n.d.";(E16-E15)/E15)
E39   =Orçamento!E16
F39   =E16
G39   =SE(E39=0;"n.d.";F39/E39)
H39   =Orçamento!K16
I39   =K16
J39   =I39-H39
K39   =SOMA(H$30:H39)
L39   =SOMA(I$30:I39)
M39   =SE(K39<=0;"n.d.";L39/K39)
B40   =B17
C40   =C17
D40   =SE(E16<=0;"n.d.";(E17-E16)/E16)
E40   =Orçamento!E17
F40   =E17
G40   =SE(E40=0;"n.d.";F40/E40)
H40   =Orçamento!K17
I40   =K17
J40   =I40-H40
K40   =SOMA(H$30:H40)
L40   =SOMA(I$30:I40)
M40   =SE(K40<=0;"n.d.";L40/K40)
B41   =B18
C41   =C18
D41   =SE(E17<=0;"n.d.";(E18-E17)/E17)
E41   =Orçamento!E18
F41   =E18
G41   =SE(E41=0;"n.d.";F41/E41)
H41   =Orçamento!K18
I41   =K18
J41   =I41-H41
K41   =SOMA(H$30:H41)
L41   =SOMA(I$30:I41)
M41   =SE(K41<=0;"n.d.";L41/K41)
~~~

## Orçamento

~~~excel
D4    =Dashboard!I4
B7    ='Dicionário de Dados'!C25
C7    ='Dicionário de Dados'!D25
D7    =SOMASES('Base de Dados'!$F$6:$F$41;'Base de Dados'!$C$6:$C$41;$B7;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E7    =SOMASES('Base de Dados'!$H$6:$H$41;'Base de Dados'!$C$6:$C$41;$B7;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F7    =SOMASES('Base de Dados'!$J$6:$J$41;'Base de Dados'!$C$6:$C$41;$B7;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G7    =SOMASES('Base de Dados'!$L$6:$L$41;'Base de Dados'!$C$6:$C$41;$B7;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H7    =SOMASES('Base de Dados'!$N$6:$N$41;'Base de Dados'!$C$6:$C$41;$B7;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I7    =SOMASES('Base de Dados'!$P$6:$P$41;'Base de Dados'!$C$6:$C$41;$B7;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J7    =SOMA(F7:I7)
K7    =E7-J7
L7    =SE(E7=0;"n.d.";K7/E7)
M7    =SEERRO(E7/D7;"n.d.")
B8    ='Dicionário de Dados'!C26
C8    ='Dicionário de Dados'!D26
D8    =SOMASES('Base de Dados'!$F$6:$F$41;'Base de Dados'!$C$6:$C$41;$B8;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E8    =SOMASES('Base de Dados'!$H$6:$H$41;'Base de Dados'!$C$6:$C$41;$B8;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F8    =SOMASES('Base de Dados'!$J$6:$J$41;'Base de Dados'!$C$6:$C$41;$B8;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G8    =SOMASES('Base de Dados'!$L$6:$L$41;'Base de Dados'!$C$6:$C$41;$B8;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H8    =SOMASES('Base de Dados'!$N$6:$N$41;'Base de Dados'!$C$6:$C$41;$B8;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I8    =SOMASES('Base de Dados'!$P$6:$P$41;'Base de Dados'!$C$6:$C$41;$B8;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J8    =SOMA(F8:I8)
K8    =E8-J8
L8    =SE(E8=0;"n.d.";K8/E8)
M8    =SEERRO(E8/D8;"n.d.")
B9    ='Dicionário de Dados'!C27
C9    ='Dicionário de Dados'!D27
D9    =SOMASES('Base de Dados'!$F$6:$F$41;'Base de Dados'!$C$6:$C$41;$B9;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E9    =SOMASES('Base de Dados'!$H$6:$H$41;'Base de Dados'!$C$6:$C$41;$B9;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F9    =SOMASES('Base de Dados'!$J$6:$J$41;'Base de Dados'!$C$6:$C$41;$B9;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G9    =SOMASES('Base de Dados'!$L$6:$L$41;'Base de Dados'!$C$6:$C$41;$B9;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H9    =SOMASES('Base de Dados'!$N$6:$N$41;'Base de Dados'!$C$6:$C$41;$B9;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I9    =SOMASES('Base de Dados'!$P$6:$P$41;'Base de Dados'!$C$6:$C$41;$B9;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J9    =SOMA(F9:I9)
K9    =E9-J9
L9    =SE(E9=0;"n.d.";K9/E9)
M9    =SEERRO(E9/D9;"n.d.")
B10   ='Dicionário de Dados'!C28
C10   ='Dicionário de Dados'!D28
D10   =SOMASES('Base de Dados'!$F$6:$F$41;'Base de Dados'!$C$6:$C$41;$B10;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E10   =SOMASES('Base de Dados'!$H$6:$H$41;'Base de Dados'!$C$6:$C$41;$B10;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F10   =SOMASES('Base de Dados'!$J$6:$J$41;'Base de Dados'!$C$6:$C$41;$B10;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G10   =SOMASES('Base de Dados'!$L$6:$L$41;'Base de Dados'!$C$6:$C$41;$B10;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H10   =SOMASES('Base de Dados'!$N$6:$N$41;'Base de Dados'!$C$6:$C$41;$B10;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I10   =SOMASES('Base de Dados'!$P$6:$P$41;'Base de Dados'!$C$6:$C$41;$B10;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J10   =SOMA(F10:I10)
K10   =E10-J10
L10   =SE(E10=0;"n.d.";K10/E10)
M10   =SEERRO(E10/D10;"n.d.")
B11   ='Dicionário de Dados'!C29
C11   ='Dicionário de Dados'!D29
D11   =SOMASES('Base de Dados'!$F$6:$F$41;'Base de Dados'!$C$6:$C$41;$B11;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E11   =SOMASES('Base de Dados'!$H$6:$H$41;'Base de Dados'!$C$6:$C$41;$B11;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F11   =SOMASES('Base de Dados'!$J$6:$J$41;'Base de Dados'!$C$6:$C$41;$B11;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G11   =SOMASES('Base de Dados'!$L$6:$L$41;'Base de Dados'!$C$6:$C$41;$B11;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H11   =SOMASES('Base de Dados'!$N$6:$N$41;'Base de Dados'!$C$6:$C$41;$B11;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I11   =SOMASES('Base de Dados'!$P$6:$P$41;'Base de Dados'!$C$6:$C$41;$B11;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J11   =SOMA(F11:I11)
K11   =E11-J11
L11   =SE(E11=0;"n.d.";K11/E11)
M11   =SEERRO(E11/D11;"n.d.")
B12   ='Dicionário de Dados'!C30
C12   ='Dicionário de Dados'!D30
D12   =SOMASES('Base de Dados'!$F$6:$F$41;'Base de Dados'!$C$6:$C$41;$B12;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E12   =SOMASES('Base de Dados'!$H$6:$H$41;'Base de Dados'!$C$6:$C$41;$B12;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F12   =SOMASES('Base de Dados'!$J$6:$J$41;'Base de Dados'!$C$6:$C$41;$B12;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G12   =SOMASES('Base de Dados'!$L$6:$L$41;'Base de Dados'!$C$6:$C$41;$B12;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H12   =SOMASES('Base de Dados'!$N$6:$N$41;'Base de Dados'!$C$6:$C$41;$B12;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I12   =SOMASES('Base de Dados'!$P$6:$P$41;'Base de Dados'!$C$6:$C$41;$B12;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J12   =SOMA(F12:I12)
K12   =E12-J12
L12   =SE(E12=0;"n.d.";K12/E12)
M12   =SEERRO(E12/D12;"n.d.")
B13   ='Dicionário de Dados'!C31
C13   ='Dicionário de Dados'!D31
D13   =SOMASES('Base de Dados'!$F$6:$F$41;'Base de Dados'!$C$6:$C$41;$B13;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E13   =SOMASES('Base de Dados'!$H$6:$H$41;'Base de Dados'!$C$6:$C$41;$B13;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F13   =SOMASES('Base de Dados'!$J$6:$J$41;'Base de Dados'!$C$6:$C$41;$B13;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G13   =SOMASES('Base de Dados'!$L$6:$L$41;'Base de Dados'!$C$6:$C$41;$B13;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H13   =SOMASES('Base de Dados'!$N$6:$N$41;'Base de Dados'!$C$6:$C$41;$B13;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I13   =SOMASES('Base de Dados'!$P$6:$P$41;'Base de Dados'!$C$6:$C$41;$B13;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J13   =SOMA(F13:I13)
K13   =E13-J13
L13   =SE(E13=0;"n.d.";K13/E13)
M13   =SEERRO(E13/D13;"n.d.")
B14   ='Dicionário de Dados'!C32
C14   ='Dicionário de Dados'!D32
D14   =SOMASES('Base de Dados'!$F$6:$F$41;'Base de Dados'!$C$6:$C$41;$B14;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E14   =SOMASES('Base de Dados'!$H$6:$H$41;'Base de Dados'!$C$6:$C$41;$B14;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F14   =SOMASES('Base de Dados'!$J$6:$J$41;'Base de Dados'!$C$6:$C$41;$B14;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G14   =SOMASES('Base de Dados'!$L$6:$L$41;'Base de Dados'!$C$6:$C$41;$B14;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H14   =SOMASES('Base de Dados'!$N$6:$N$41;'Base de Dados'!$C$6:$C$41;$B14;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I14   =SOMASES('Base de Dados'!$P$6:$P$41;'Base de Dados'!$C$6:$C$41;$B14;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J14   =SOMA(F14:I14)
K14   =E14-J14
L14   =SE(E14=0;"n.d.";K14/E14)
M14   =SEERRO(E14/D14;"n.d.")
B15   ='Dicionário de Dados'!C33
C15   ='Dicionário de Dados'!D33
D15   =SOMASES('Base de Dados'!$F$6:$F$41;'Base de Dados'!$C$6:$C$41;$B15;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E15   =SOMASES('Base de Dados'!$H$6:$H$41;'Base de Dados'!$C$6:$C$41;$B15;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F15   =SOMASES('Base de Dados'!$J$6:$J$41;'Base de Dados'!$C$6:$C$41;$B15;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G15   =SOMASES('Base de Dados'!$L$6:$L$41;'Base de Dados'!$C$6:$C$41;$B15;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H15   =SOMASES('Base de Dados'!$N$6:$N$41;'Base de Dados'!$C$6:$C$41;$B15;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I15   =SOMASES('Base de Dados'!$P$6:$P$41;'Base de Dados'!$C$6:$C$41;$B15;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J15   =SOMA(F15:I15)
K15   =E15-J15
L15   =SE(E15=0;"n.d.";K15/E15)
M15   =SEERRO(E15/D15;"n.d.")
B16   ='Dicionário de Dados'!C34
C16   ='Dicionário de Dados'!D34
D16   =SOMASES('Base de Dados'!$F$6:$F$41;'Base de Dados'!$C$6:$C$41;$B16;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E16   =SOMASES('Base de Dados'!$H$6:$H$41;'Base de Dados'!$C$6:$C$41;$B16;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F16   =SOMASES('Base de Dados'!$J$6:$J$41;'Base de Dados'!$C$6:$C$41;$B16;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G16   =SOMASES('Base de Dados'!$L$6:$L$41;'Base de Dados'!$C$6:$C$41;$B16;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H16   =SOMASES('Base de Dados'!$N$6:$N$41;'Base de Dados'!$C$6:$C$41;$B16;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I16   =SOMASES('Base de Dados'!$P$6:$P$41;'Base de Dados'!$C$6:$C$41;$B16;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J16   =SOMA(F16:I16)
K16   =E16-J16
L16   =SE(E16=0;"n.d.";K16/E16)
M16   =SEERRO(E16/D16;"n.d.")
B17   ='Dicionário de Dados'!C35
C17   ='Dicionário de Dados'!D35
D17   =SOMASES('Base de Dados'!$F$6:$F$41;'Base de Dados'!$C$6:$C$41;$B17;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E17   =SOMASES('Base de Dados'!$H$6:$H$41;'Base de Dados'!$C$6:$C$41;$B17;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F17   =SOMASES('Base de Dados'!$J$6:$J$41;'Base de Dados'!$C$6:$C$41;$B17;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G17   =SOMASES('Base de Dados'!$L$6:$L$41;'Base de Dados'!$C$6:$C$41;$B17;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H17   =SOMASES('Base de Dados'!$N$6:$N$41;'Base de Dados'!$C$6:$C$41;$B17;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I17   =SOMASES('Base de Dados'!$P$6:$P$41;'Base de Dados'!$C$6:$C$41;$B17;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J17   =SOMA(F17:I17)
K17   =E17-J17
L17   =SE(E17=0;"n.d.";K17/E17)
M17   =SEERRO(E17/D17;"n.d.")
B18   ='Dicionário de Dados'!C36
C18   ='Dicionário de Dados'!D36
D18   =SOMASES('Base de Dados'!$F$6:$F$41;'Base de Dados'!$C$6:$C$41;$B18;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
E18   =SOMASES('Base de Dados'!$H$6:$H$41;'Base de Dados'!$C$6:$C$41;$B18;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
F18   =SOMASES('Base de Dados'!$J$6:$J$41;'Base de Dados'!$C$6:$C$41;$B18;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
G18   =SOMASES('Base de Dados'!$L$6:$L$41;'Base de Dados'!$C$6:$C$41;$B18;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
H18   =SOMASES('Base de Dados'!$N$6:$N$41;'Base de Dados'!$C$6:$C$41;$B18;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
I18   =SOMASES('Base de Dados'!$P$6:$P$41;'Base de Dados'!$C$6:$C$41;$B18;'Base de Dados'!$E$6:$E$41;SE(Dashboard!$I$4="Todas";"*";Dashboard!$I$4))
J18   =SOMA(F18:I18)
K18   =E18-J18
L18   =SE(E18=0;"n.d.";K18/E18)
M18   =SEERRO(E18/D18;"n.d.")
D22   =SOMASES(D$7:D$18;$C$7:$C$18;$B22)
E22   =SOMASES(E$7:E$18;$C$7:$C$18;$B22)
F22   =SOMASES(F$7:F$18;$C$7:$C$18;$B22)
G22   =SOMASES(G$7:G$18;$C$7:$C$18;$B22)
H22   =SOMASES(H$7:H$18;$C$7:$C$18;$B22)
I22   =SOMASES(I$7:I$18;$C$7:$C$18;$B22)
J22   =SOMA(F22:I22)
K22   =E22-J22
L22   =SE(E22=0;"n.d.";K22/E22)
M22   =SEERRO(E22/D22;"n.d.")
D23   =SOMASES(D$7:D$18;$C$7:$C$18;$B23)
E23   =SOMASES(E$7:E$18;$C$7:$C$18;$B23)
F23   =SOMASES(F$7:F$18;$C$7:$C$18;$B23)
G23   =SOMASES(G$7:G$18;$C$7:$C$18;$B23)
H23   =SOMASES(H$7:H$18;$C$7:$C$18;$B23)
I23   =SOMASES(I$7:I$18;$C$7:$C$18;$B23)
J23   =SOMA(F23:I23)
K23   =E23-J23
L23   =SE(E23=0;"n.d.";K23/E23)
M23   =SEERRO(E23/D23;"n.d.")
D24   =SOMASES(D$7:D$18;$C$7:$C$18;$B24)
E24   =SOMASES(E$7:E$18;$C$7:$C$18;$B24)
F24   =SOMASES(F$7:F$18;$C$7:$C$18;$B24)
G24   =SOMASES(G$7:G$18;$C$7:$C$18;$B24)
H24   =SOMASES(H$7:H$18;$C$7:$C$18;$B24)
I24   =SOMASES(I$7:I$18;$C$7:$C$18;$B24)
J24   =SOMA(F24:I24)
K24   =E24-J24
L24   =SE(E24=0;"n.d.";K24/E24)
M24   =SEERRO(E24/D24;"n.d.")
D25   =SOMASES(D$7:D$18;$C$7:$C$18;$B25)
E25   =SOMASES(E$7:E$18;$C$7:$C$18;$B25)
F25   =SOMASES(F$7:F$18;$C$7:$C$18;$B25)
G25   =SOMASES(G$7:G$18;$C$7:$C$18;$B25)
H25   =SOMASES(H$7:H$18;$C$7:$C$18;$B25)
I25   =SOMASES(I$7:I$18;$C$7:$C$18;$B25)
J25   =SOMA(F25:I25)
K25   =E25-J25
L25   =SE(E25=0;"n.d.";K25/E25)
M25   =SEERRO(E25/D25;"n.d.")
D26   =SOMA(D7:D18)
E26   =SOMA(E7:E18)
F26   =SOMA(F7:F18)
G26   =SOMA(G7:G18)
H26   =SOMA(H7:H18)
I26   =SOMA(I7:I18)
J26   =SOMA(F26:I26)
K26   =E26-J26
L26   =SE(E26=0;"n.d.";K26/E26)
M26   =SEERRO(E26/D26;"n.d.")
~~~

## Base de Dados

~~~excel
B4    =SE(CONT.SES(S6:S41;"Revisar")>0;"Revisar registros antes de analisar";"Conferência de dados concluída")
C6    =PROCV(MÊS(B6);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D6    =PROCV(MÊS(B6);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S6    =SE(OU(ANO(B6)<>2025;CONT.NÚM(F6:Q6)<>12;CONT.SES(C$6:C$41;C6;E$6:E$41;E6)<>1;E(G6=0;I6<>0);E(F6=0;H6<>0));"Revisar";"OK")
C7    =PROCV(MÊS(B7);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D7    =PROCV(MÊS(B7);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S7    =SE(OU(ANO(B7)<>2025;CONT.NÚM(F7:Q7)<>12;CONT.SES(C$6:C$41;C7;E$6:E$41;E7)<>1;E(G7=0;I7<>0);E(F7=0;H7<>0));"Revisar";"OK")
C8    =PROCV(MÊS(B8);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D8    =PROCV(MÊS(B8);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S8    =SE(OU(ANO(B8)<>2025;CONT.NÚM(F8:Q8)<>12;CONT.SES(C$6:C$41;C8;E$6:E$41;E8)<>1;E(G8=0;I8<>0);E(F8=0;H8<>0));"Revisar";"OK")
C9    =PROCV(MÊS(B9);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D9    =PROCV(MÊS(B9);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S9    =SE(OU(ANO(B9)<>2025;CONT.NÚM(F9:Q9)<>12;CONT.SES(C$6:C$41;C9;E$6:E$41;E9)<>1;E(G9=0;I9<>0);E(F9=0;H9<>0));"Revisar";"OK")
C10   =PROCV(MÊS(B10);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D10   =PROCV(MÊS(B10);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S10   =SE(OU(ANO(B10)<>2025;CONT.NÚM(F10:Q10)<>12;CONT.SES(C$6:C$41;C10;E$6:E$41;E10)<>1;E(G10=0;I10<>0);E(F10=0;H10<>0));"Revisar";"OK")
C11   =PROCV(MÊS(B11);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D11   =PROCV(MÊS(B11);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S11   =SE(OU(ANO(B11)<>2025;CONT.NÚM(F11:Q11)<>12;CONT.SES(C$6:C$41;C11;E$6:E$41;E11)<>1;E(G11=0;I11<>0);E(F11=0;H11<>0));"Revisar";"OK")
C12   =PROCV(MÊS(B12);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D12   =PROCV(MÊS(B12);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S12   =SE(OU(ANO(B12)<>2025;CONT.NÚM(F12:Q12)<>12;CONT.SES(C$6:C$41;C12;E$6:E$41;E12)<>1;E(G12=0;I12<>0);E(F12=0;H12<>0));"Revisar";"OK")
C13   =PROCV(MÊS(B13);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D13   =PROCV(MÊS(B13);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S13   =SE(OU(ANO(B13)<>2025;CONT.NÚM(F13:Q13)<>12;CONT.SES(C$6:C$41;C13;E$6:E$41;E13)<>1;E(G13=0;I13<>0);E(F13=0;H13<>0));"Revisar";"OK")
C14   =PROCV(MÊS(B14);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D14   =PROCV(MÊS(B14);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S14   =SE(OU(ANO(B14)<>2025;CONT.NÚM(F14:Q14)<>12;CONT.SES(C$6:C$41;C14;E$6:E$41;E14)<>1;E(G14=0;I14<>0);E(F14=0;H14<>0));"Revisar";"OK")
C15   =PROCV(MÊS(B15);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D15   =PROCV(MÊS(B15);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S15   =SE(OU(ANO(B15)<>2025;CONT.NÚM(F15:Q15)<>12;CONT.SES(C$6:C$41;C15;E$6:E$41;E15)<>1;E(G15=0;I15<>0);E(F15=0;H15<>0));"Revisar";"OK")
C16   =PROCV(MÊS(B16);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D16   =PROCV(MÊS(B16);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S16   =SE(OU(ANO(B16)<>2025;CONT.NÚM(F16:Q16)<>12;CONT.SES(C$6:C$41;C16;E$6:E$41;E16)<>1;E(G16=0;I16<>0);E(F16=0;H16<>0));"Revisar";"OK")
C17   =PROCV(MÊS(B17);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D17   =PROCV(MÊS(B17);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S17   =SE(OU(ANO(B17)<>2025;CONT.NÚM(F17:Q17)<>12;CONT.SES(C$6:C$41;C17;E$6:E$41;E17)<>1;E(G17=0;I17<>0);E(F17=0;H17<>0));"Revisar";"OK")
C18   =PROCV(MÊS(B18);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D18   =PROCV(MÊS(B18);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S18   =SE(OU(ANO(B18)<>2025;CONT.NÚM(F18:Q18)<>12;CONT.SES(C$6:C$41;C18;E$6:E$41;E18)<>1;E(G18=0;I18<>0);E(F18=0;H18<>0));"Revisar";"OK")
C19   =PROCV(MÊS(B19);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D19   =PROCV(MÊS(B19);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S19   =SE(OU(ANO(B19)<>2025;CONT.NÚM(F19:Q19)<>12;CONT.SES(C$6:C$41;C19;E$6:E$41;E19)<>1;E(G19=0;I19<>0);E(F19=0;H19<>0));"Revisar";"OK")
C20   =PROCV(MÊS(B20);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D20   =PROCV(MÊS(B20);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S20   =SE(OU(ANO(B20)<>2025;CONT.NÚM(F20:Q20)<>12;CONT.SES(C$6:C$41;C20;E$6:E$41;E20)<>1;E(G20=0;I20<>0);E(F20=0;H20<>0));"Revisar";"OK")
C21   =PROCV(MÊS(B21);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D21   =PROCV(MÊS(B21);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S21   =SE(OU(ANO(B21)<>2025;CONT.NÚM(F21:Q21)<>12;CONT.SES(C$6:C$41;C21;E$6:E$41;E21)<>1;E(G21=0;I21<>0);E(F21=0;H21<>0));"Revisar";"OK")
C22   =PROCV(MÊS(B22);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D22   =PROCV(MÊS(B22);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S22   =SE(OU(ANO(B22)<>2025;CONT.NÚM(F22:Q22)<>12;CONT.SES(C$6:C$41;C22;E$6:E$41;E22)<>1;E(G22=0;I22<>0);E(F22=0;H22<>0));"Revisar";"OK")
C23   =PROCV(MÊS(B23);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D23   =PROCV(MÊS(B23);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S23   =SE(OU(ANO(B23)<>2025;CONT.NÚM(F23:Q23)<>12;CONT.SES(C$6:C$41;C23;E$6:E$41;E23)<>1;E(G23=0;I23<>0);E(F23=0;H23<>0));"Revisar";"OK")
C24   =PROCV(MÊS(B24);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D24   =PROCV(MÊS(B24);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S24   =SE(OU(ANO(B24)<>2025;CONT.NÚM(F24:Q24)<>12;CONT.SES(C$6:C$41;C24;E$6:E$41;E24)<>1;E(G24=0;I24<>0);E(F24=0;H24<>0));"Revisar";"OK")
C25   =PROCV(MÊS(B25);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D25   =PROCV(MÊS(B25);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S25   =SE(OU(ANO(B25)<>2025;CONT.NÚM(F25:Q25)<>12;CONT.SES(C$6:C$41;C25;E$6:E$41;E25)<>1;E(G25=0;I25<>0);E(F25=0;H25<>0));"Revisar";"OK")
C26   =PROCV(MÊS(B26);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D26   =PROCV(MÊS(B26);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S26   =SE(OU(ANO(B26)<>2025;CONT.NÚM(F26:Q26)<>12;CONT.SES(C$6:C$41;C26;E$6:E$41;E26)<>1;E(G26=0;I26<>0);E(F26=0;H26<>0));"Revisar";"OK")
C27   =PROCV(MÊS(B27);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D27   =PROCV(MÊS(B27);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S27   =SE(OU(ANO(B27)<>2025;CONT.NÚM(F27:Q27)<>12;CONT.SES(C$6:C$41;C27;E$6:E$41;E27)<>1;E(G27=0;I27<>0);E(F27=0;H27<>0));"Revisar";"OK")
C28   =PROCV(MÊS(B28);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D28   =PROCV(MÊS(B28);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S28   =SE(OU(ANO(B28)<>2025;CONT.NÚM(F28:Q28)<>12;CONT.SES(C$6:C$41;C28;E$6:E$41;E28)<>1;E(G28=0;I28<>0);E(F28=0;H28<>0));"Revisar";"OK")
C29   =PROCV(MÊS(B29);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D29   =PROCV(MÊS(B29);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S29   =SE(OU(ANO(B29)<>2025;CONT.NÚM(F29:Q29)<>12;CONT.SES(C$6:C$41;C29;E$6:E$41;E29)<>1;E(G29=0;I29<>0);E(F29=0;H29<>0));"Revisar";"OK")
C30   =PROCV(MÊS(B30);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D30   =PROCV(MÊS(B30);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S30   =SE(OU(ANO(B30)<>2025;CONT.NÚM(F30:Q30)<>12;CONT.SES(C$6:C$41;C30;E$6:E$41;E30)<>1;E(G30=0;I30<>0);E(F30=0;H30<>0));"Revisar";"OK")
C31   =PROCV(MÊS(B31);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D31   =PROCV(MÊS(B31);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S31   =SE(OU(ANO(B31)<>2025;CONT.NÚM(F31:Q31)<>12;CONT.SES(C$6:C$41;C31;E$6:E$41;E31)<>1;E(G31=0;I31<>0);E(F31=0;H31<>0));"Revisar";"OK")
C32   =PROCV(MÊS(B32);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D32   =PROCV(MÊS(B32);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S32   =SE(OU(ANO(B32)<>2025;CONT.NÚM(F32:Q32)<>12;CONT.SES(C$6:C$41;C32;E$6:E$41;E32)<>1;E(G32=0;I32<>0);E(F32=0;H32<>0));"Revisar";"OK")
C33   =PROCV(MÊS(B33);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D33   =PROCV(MÊS(B33);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S33   =SE(OU(ANO(B33)<>2025;CONT.NÚM(F33:Q33)<>12;CONT.SES(C$6:C$41;C33;E$6:E$41;E33)<>1;E(G33=0;I33<>0);E(F33=0;H33<>0));"Revisar";"OK")
C34   =PROCV(MÊS(B34);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D34   =PROCV(MÊS(B34);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S34   =SE(OU(ANO(B34)<>2025;CONT.NÚM(F34:Q34)<>12;CONT.SES(C$6:C$41;C34;E$6:E$41;E34)<>1;E(G34=0;I34<>0);E(F34=0;H34<>0));"Revisar";"OK")
C35   =PROCV(MÊS(B35);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D35   =PROCV(MÊS(B35);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S35   =SE(OU(ANO(B35)<>2025;CONT.NÚM(F35:Q35)<>12;CONT.SES(C$6:C$41;C35;E$6:E$41;E35)<>1;E(G35=0;I35<>0);E(F35=0;H35<>0));"Revisar";"OK")
C36   =PROCV(MÊS(B36);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D36   =PROCV(MÊS(B36);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S36   =SE(OU(ANO(B36)<>2025;CONT.NÚM(F36:Q36)<>12;CONT.SES(C$6:C$41;C36;E$6:E$41;E36)<>1;E(G36=0;I36<>0);E(F36=0;H36<>0));"Revisar";"OK")
C37   =PROCV(MÊS(B37);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D37   =PROCV(MÊS(B37);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S37   =SE(OU(ANO(B37)<>2025;CONT.NÚM(F37:Q37)<>12;CONT.SES(C$6:C$41;C37;E$6:E$41;E37)<>1;E(G37=0;I37<>0);E(F37=0;H37<>0));"Revisar";"OK")
C38   =PROCV(MÊS(B38);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D38   =PROCV(MÊS(B38);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S38   =SE(OU(ANO(B38)<>2025;CONT.NÚM(F38:Q38)<>12;CONT.SES(C$6:C$41;C38;E$6:E$41;E38)<>1;E(G38=0;I38<>0);E(F38=0;H38<>0));"Revisar";"OK")
C39   =PROCV(MÊS(B39);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D39   =PROCV(MÊS(B39);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S39   =SE(OU(ANO(B39)<>2025;CONT.NÚM(F39:Q39)<>12;CONT.SES(C$6:C$41;C39;E$6:E$41;E39)<>1;E(G39=0;I39<>0);E(F39=0;H39<>0));"Revisar";"OK")
C40   =PROCV(MÊS(B40);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D40   =PROCV(MÊS(B40);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S40   =SE(OU(ANO(B40)<>2025;CONT.NÚM(F40:Q40)<>12;CONT.SES(C$6:C$41;C40;E$6:E$41;E40)<>1;E(G40=0;I40<>0);E(F40=0;H40<>0));"Revisar";"OK")
C41   =PROCV(MÊS(B41);'Dicionário de Dados'!$B$25:$D$36;2;FALSO)
D41   =PROCV(MÊS(B41);'Dicionário de Dados'!$B$25:$D$36;3;FALSO)
S41   =SE(OU(ANO(B41)<>2025;CONT.NÚM(F41:Q41)<>12;CONT.SES(C$6:C$41;C41;E$6:E$41;E41)<>1;E(G41=0;I41<>0);E(F41=0;H41<>0));"Revisar";"OK")
~~~
