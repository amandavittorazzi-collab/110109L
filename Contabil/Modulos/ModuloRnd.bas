Attribute VB_Name = "ModuloRnd"
Public Declare Function MKMS$ Lib "BIBL001.DLL" (ByVal s As Single)
Public Declare Function MKMD$ Lib "BIBL001.DLL" (ByVal d As Double)
Public Declare Function CVMS! Lib "BIBL001.DLL" (X As String)
Public Declare Function CVMD# Lib "BIBL001.DLL" (X As String)
Type TRaisTxt
    Rais                 As String * 540
    RaisFiller           As String * 11
End Type
Type TCadChe
    CheCli               As String * 5
    CheDoc               As String * 8
    CheEsp               As String * 2
    CheBco               As String * 3
    CheEmi               As String * 30
    CheObs               As String * 30
    CheDem               As String * 6
    CheVen               As String * 6
    CheDpg               As String * 6
    CheVal               As String * 8
    CheExi               As String * 1
    CheAge               As String * 4
    CheCta               As String * 10
    CheInc               As String * 1
    CheUsu               As String * 1
    CheCob               As String * 3
    CheFil               As String * 4
End Type
Type TCadCr
    WADocumento         As String * 8
    WBCliente           As String * 5
    WCEmissao           As String * 6
    WDValor             As String * 8
    WEVencto            As String * 6
    WFPagamto           As String * 6
    WGEspecie           As String * 2
    WHObser             As String * 11
    WVVendedor          As String * 2
    WEEfetivado         As String * 1
    WILocal             As String * 2
    WJParcial           As String * 1
    WKVlrPago           As String * 8
End Type
Type TCadCrPko
    WADocumento         As String * 8
    WBCliente           As String * 5
    WCEmissao           As String * 6
    WDValor             As String * 8
    WEVencto            As String * 6
    WFPagamto           As String * 6
    WGEspecie           As String * 2
    WHObser             As String * 7
    WVVendedor          As String * 2
    WOObser             As String * 4
    WEEfetivado         As String * 1
    WILocal             As String * 2
    WJParcial           As String * 1
    WKVlrPago           As String * 8
End Type
Type TCadCrBalau
    WADocumento         As String * 8
    WBCliente           As String * 5
    WCEmissao           As String * 6
    WDValor             As String * 8
    WEVencto            As String * 6
    WFPagamto           As String * 6
    WGEspecie           As String * 2
    WHObser             As String * 12
    WVEmitido           As String * 1
    WEEfetivado         As String * 1
    WILocal             As String * 2
    WJParcial           As String * 1
    WKVlrPago           As String * 8
    WEmpresa            As String * 2
End Type
Type TCadFam
    CadFam_CODIGO            As String * 5                       '01
    CadFam_NOME              As String * 30                      '02
    CadFam_EXISTE            As String * 1                       '03
End Type
Type TCadProBalauPre
    'Open "F:\VAREJO\CADPRO" + EMPCOD$ + ".PRE For Random Access Read Write Shared AS  #1 Len = 19
     CadProBalauPre_Frete             As String * 4
     CadProBalauPre_Custo             As String * 8
     CadProBalauPre_Venda             As String * 8
     CadProBalauPre_Tabela            As String * 8
     CadProBalauPre_Margem            As String * 4
End Type
Type TCadPro
    'Open "F:\VAREJO\CADPRO.RND" For Random Access Read Write Shared AS  #1 Len = 900
     CadPro_Ph001             As String * 10
     CadPro_Ph002             As String * 40
     CadPro_Ph003             As String * 15
     CadPro_Ph004             As String * 8
     CadPro_Ph005             As String * 4
     CadPro_Ph006             As String * 4
     CadPro_Ph007             As String * 8
     CadPro_Ph008             As String * 4
     CadPro_Ph009             As String * 8
     CadPro_Ph010             As String * 6
     CadPro_Ph011NF           As Integer
     CadPro_Ph011ME           As Integer
     CadPro_Ph012             As String * 3
     CadPro_Ph013             As String * 1
     CadPro_Ph014             As String * 2
     CadPro_Ph015             As String * 8
     CadPro_Ph016             As String * 8
     CadPro_Ph017             As String * 6
     CadPro_Ph018             As String * 6
     CadPro_Ph019             As String * 6
     CadPro_Ph020             As String * 6
     CadPro_Ph021             As String * 6
     CadPro_Ph022             As String * 6
     CadPro_Ph023             As String * 6
     CadPro_Ph024             As String * 6
     CadPro_Ph025             As String * 6
     CadPro_Ph026             As String * 6
     CadPro_Ph027             As String * 4
     CadPro_Ph028             As String * 4
     CadPro_Ph029             As String * 4
     CadPro_Ph030             As String * 4
     CadPro_Ph031             As String * 4
     CadPro_Ph032             As String * 4
     CadPro_Ph033             As String * 4
     CadPro_Ph034             As String * 4
     CadPro_Ph035             As String * 4
     CadPro_Ph036             As String * 4
     CadPro_Ph037             As String * 8
     CadPro_Ph038             As String * 8
     CadPro_Ph039             As String * 8
     CadPro_Ph040             As String * 8
     CadPro_Ph041             As String * 8
     CadPro_Ph042             As String * 8
     CadPro_Ph043             As String * 8
     CadPro_Ph044             As String * 8
     CadPro_Ph045             As String * 8
     CadPro_Ph046             As String * 8
     CadPro_Ph047             As String * 4
     CadPro_Ph048             As String * 4
     CadPro_Ph049             As String * 4
     CadPro_Ph050             As String * 4
     CadPro_Ph051             As String * 4
     CadPro_Ph052             As String * 4
     CadPro_Ph053             As String * 4
     CadPro_Ph054             As String * 4
     CadPro_Ph055             As String * 4
     CadPro_Ph056             As String * 4
     CadPro_Ph057             As String * 4
     CadPro_Ph058             As String * 4
     CadPro_Ph059             As String * 4
     CadPro_Ph060             As String * 4
     CadPro_Ph061             As String * 4
     CadPro_Ph062             As String * 4
     CadPro_Ph063             As String * 4
     CadPro_Ph064             As String * 4
     CadPro_Ph065             As String * 4
     CadPro_Ph066             As String * 4
     CadPro_Ph067             As String * 4
     CadPro_Ph068             As String * 4
     CadPro_Ph069             As String * 4
     CadPro_Ph070             As String * 4
     CadPro_Ph071             As String * 4
     CadPro_Ph072             As String * 4
     CadPro_Ph073             As String * 4
     CadPro_Ph074             As String * 4
     CadPro_Ph075             As String * 4
     CadPro_Ph076             As String * 4
     CadPro_Ph077             As String * 6
     CadPro_Ph078             As String * 6
     CadPro_Ph079             As String * 6
     CadPro_Ph080             As String * 6
     CadPro_Ph081             As String * 6
     CadPro_Ph082             As String * 6
     CadPro_Ph083             As String * 6
     CadPro_Ph084             As String * 6
     CadPro_Ph085             As String * 6
     CadPro_Ph086             As String * 6
     CadPro_Ph087             As String * 4
     CadPro_Ph088             As String * 4
     CadPro_Ph089             As String * 4
     CadPro_Ph090             As String * 4
     CadPro_Ph091             As String * 4
     CadPro_Ph092             As String * 4
     CadPro_Ph093             As String * 4
     CadPro_Ph094             As String * 4
     CadPro_Ph095             As String * 4
     CadPro_Ph096             As String * 4
     CadPro_Ph097             As String * 6
     CadPro_Ph098             As String * 6
     CadPro_Ph099             As String * 6
     CadPro_Ph100             As String * 6
     CadPro_Ph101             As String * 6
     CadPro_Ph102             As String * 6
     CadPro_Ph103             As String * 6
     CadPro_Ph104             As String * 6
     CadPro_Ph105             As String * 6
     CadPro_Ph106             As String * 6
     CadPro_Ph107             As String * 4
     CadPro_Ph108             As String * 4
     CadPro_Ph109             As String * 4
     CadPro_Ph110             As String * 4
     CadPro_Ph111             As String * 4
     CadPro_Ph112             As String * 4
     CadPro_Ph113             As String * 4
     CadPro_Ph114             As String * 4
     CadPro_Ph115             As String * 4
     CadPro_Ph116             As String * 4
     CadPro_Ph117             As String * 4
     CadPro_Ph118             As String * 4
     CadPro_Ph119             As String * 4
     CadPro_Ph120             As String * 4
     CadPro_Ph121             As String * 4
     CadPro_Ph122             As String * 4
     CadPro_Ph123             As String * 4
     CadPro_Ph124             As String * 4
     CadPro_Ph125             As String * 4
     CadPro_Ph126             As String * 4
     CadPro_Ph127             As String * 4
     CadPro_Ph128             As String * 4
     CadPro_Ph129             As String * 4
     CadPro_Ph130             As String * 4
     CadPro_Ph131             As String * 4
     CadPro_Ph132             As String * 4
     CadPro_Ph133             As String * 4
     CadPro_Ph134             As String * 4
     CadPro_Ph135             As String * 4
     CadPro_Ph136             As String * 4
     CadPro_Ph137             As String * 4
     CadPro_Ph138             As String * 4
     CadPro_Ph139             As String * 4
     CadPro_Ph140             As String * 4
     CadPro_Ph141             As String * 4
     CadPro_Ph142             As String * 4
     CadPro_Ph143             As String * 4
     CadPro_Ph144             As String * 4
     CadPro_Ph145             As String * 4
     CadPro_Ph146             As String * 4
     CadPro_Ph147             As String * 1
     CadPro_Ph148             As String * 1
     CadPro_Ph149             As String * 1
     CadPro_Ph150             As String * 1
     CadPro_Ph151             As String * 1
     CadPro_Ph152             As String * 1
     CadPro_Ph153             As String * 1
     CadPro_Ph154             As String * 1
     CadPro_Ph155             As String * 1
     CadPro_Ph156             As String * 1
     CadPro_Ph157             As String * 4
     CadPro_Ph158             As String * 4
     CadPro_Ph159             As String * 4
     CadPro_Ph160             As String * 4
     CadPro_Ph161             As String * 4
     CadPro_Ph162             As String * 4
     CadPro_Ph163             As String * 4
     CadPro_Ph164             As String * 4
     CadPro_Ph165             As String * 4
     CadPro_Ph166             As String * 4
     CadPro_Ph167             As String * 4
     CadPro_Ph168             As String * 4
     CadPro_Ph169             As String * 4
     CadPro_Ph170             As String * 4
     CadPro_Ph171             As String * 4
     CadPro_Ph172             As String * 4
     CadPro_Ph173             As String * 4
     CadPro_Ph174             As String * 4
     CadPro_Ph175             As String * 4
     CadPro_Ph176             As String * 4
     CadPro_Ph177             As String * 2
     CadPro_Ph178             As String * 2
     CadPro_Ph179             As String * 2
     CadPro_Ph180             As String * 2
     CadPro_Ph181             As String * 2
     CadPro_Ph182             As String * 2
     CadPro_Ph183             As String * 2
     CadPro_Ph184             As String * 2
     CadPro_Ph185             As String * 2
     CadPro_Ph186             As String * 2
     CadPro_Ph187             As String * 2
     CadPro_Ph188             As String * 2
     CadPro_Ph189             As String * 2
     CadPro_Ph190             As String * 2
     CadPro_Ph191             As String * 2
     CadPro_Ph192             As String * 2
     CadPro_Ph193             As String * 2
     CadPro_Ph194             As String * 2
     CadPro_Ph195             As String * 2
     CadPro_Ph196             As String * 2
     CadPro_Ph197             As String * 1
     CadPro_Ph198             As String * 1
     CadPro_Ph199             As String * 1
     CadPro_Ph200             As String * 1
     CadPro_Ph201             As String * 1
     CadPro_Ph202             As String * 1
     CadPro_Ph203             As String * 1
     CadPro_Ph204             As String * 1
     CadPro_Ph205             As String * 1
     CadPro_Ph206             As String * 1
     CadPro_Ph207             As String * 1
     CadPro_Ph208             As String * 1
     CadPro_Ph209             As String * 1
     CadPro_Ph210             As String * 1
     CadPro_Ph211             As String * 1
     CadPro_Ph212             As Integer
End Type
Type TCadProBlq
    CadProBlq_Bloqueio           As String * 4
End Type
Type TCadProBar
    'Open "F:\VAREJO\CADPRO.BAR" For Random Access Read Write Shared AS  #2 Len = 100
     CadProBar_Barra          As String * 13                     '
     CadProBar_Descricao      As String * 50
     CadProBar_DesRed         As String * 13
     CadProBar_DatAlt         As String * 6
     CadProBar_Barra2         As String * 13
     CadProBar_Cadastro       As String * 4
     CadProBar_Reserva        As String * 1
End Type
Type TCadProEco
    'Open "F:\VAREJO\CADPRO.ECO" For Random Access Read Write Shared AS  #3 Len = 128
     CadProEco_DesEcoDos      As String * 50                     '
     CadProEco_MixEco         As String * 1
     CadProEco_DesEcoWin      As String * 60
End Type
Type TCadProMix
    'Open "F:\VAREJO\CADPRO.MIX" For Random Access Read Write Shared AS  #3 Len = 20
     CadProMix_Lojas          As String * 20
End Type
Type TCadProPra
    'Open "F:\VAREJO\DADPRO.RND" For Random Access Read Write Shared AS  #3 Len = 200
     CadProPra_Filler         As String * 72
     CadProPra_Praticado      As String * 8
     CadProPra_Filler2        As String * 120
End Type
Type TByteRnd
    'Open "F:\SERASA\RATING.TXT" For Random Access Read Write Shared AS  #' Len = 1
     ByteArq                  As String * 1
End Type
