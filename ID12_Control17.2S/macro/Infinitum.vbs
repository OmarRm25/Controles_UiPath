Sub Main()
  Dim HostExplorer
  Dim MyHost
  Dim iPSUpdateTime

  Dim xlApp
  set xlApp = CreateObject("excel.application")
  xlApp.Visible = True
  xlApp.Workbooks.Open("C:\Users\user_pruebas\Downloads\ACC_PFR_24072025.xlsx")
  XLApp.Displayalerts = false


   MAQUINA="PISA\PISA_GDL"

  On Error GoTo ErrorCheck

  Set HostExplorer = CreateObject("HostExplorer") ' Initialize HostExplorer Object
  Set MyHost = HostExplorer.HostFromProfile(MAQUINA) ' Set object for the desired session

  iPSUpdateTime = 30   ' PS Update wait time set to 60 seconds


    FOR RENGLON = 1863 TO 1975 STEP 1
        TEL= XLApp.Cells(RENGLON,2).Value
        MyHost.Keys(TEL)
        MyHost.RunCmd("Enter")
        MyHost.WaitPSUpdated iPSUpdateTime, TRUE
        MyHost.RunCmd("Reset")        
    
        LINEA1=HostExplorer.CurrentHost.Row (8)   
        TELPISA=trim(Mid(LINEA1,5,10))    
        SEC=trim(Mid(LINEA1,16,1))    
        NOMCLIENTE=trim(Mid(LINEA1,18,25))    
        FACTURACON=trim(Mid(LINEA1,44,10))    
        CICLOTRA=trim(Mid(LINEA1,62,2))    
        TS=trim(Mid(LINEA1,65,2))            
        CONECTA=trim(Mid(LINEA1,68,6))    
        DESCONECTA=trim(Mid(LINEA1,75,6))    

        IF VAL(TEL)=VAL(TELPISA) THEN
        
            XLApp.Cells(RENGLON,4).Value = TELPISA
            XLApp.Cells(RENGLON,5).Value = SEC
            XLApp.Cells(RENGLON,6).Value = NOMCLIENTE
            XLApp.Cells(RENGLON,7).Value = FACTURACON
            XLApp.Cells(RENGLON,8).Value = CICLOTRA
            XLApp.Cells(RENGLON,9).Value = TS
            XLApp.Cells(RENGLON,10).Value = CONECTA
            XLApp.Cells(RENGLON,11).Value = DESCONECTA
                        

             IF DESCONECTA="000000" THEN
                XLApp.Cells(RENGLON,12).Value = "ACTIVO"
                'ENTRA A REVISAR SERVICIO Y EQUIPO
                MyHost.RunCmd("TAB")
                MyHost.Keys("7")
                MyHost.RunCmd("Enter")
                MyHost.WaitPSUpdated iPSUpdateTime, TRUE
                MyHost.RunCmd("Reset")
                
                'Servicio:,VSI                 
                'Tec.Acceso:,TBA/IMS

               
                SERVICIO = TRIM(MID(HostExplorer.CurrentHost.Row(6),1,40))
                TECACCESO = TRIM(MID(HostExplorer.CurrentHost.Row(7),21,40))

                XLApp.Cells(RENGLON,68).Value = SERVICIO
                XLApp.Cells(RENGLON,69).Value = TECACCESO
                
                CAPAG = TRIM(MID(HostExplorer.CurrentHost.Row(23),16,5))
                
                comtador=1

                WHILE CAPAG = "AvP�g" or contador=1
                
                FOR RECORRE = 11 TO 20
                        ETIQ  = trim(MID(HostExplorer.CurrentHost.Row (RECORRE),53,9))
                        ITEM  = trim(MID(HostExplorer.CurrentHost.Row (RECORRE),2,5))
                        NSEC  = TRIM(MID(HostExplorer.CurrentHost.Row (RECORRE),11,1))
                        CCP   = TRIM(MID(HostExplorer.CurrentHost.Row (RECORRE),13,1))
                        CCT   = TRIM(MID(HostExplorer.CurrentHost.Row (RECORRE),15,1))
                        CCA   = TRIM(MID(HostExplorer.CurrentHost.Row (RECORRE),17,1))
                        TARFA = TRIM(MID(HostExplorer.CurrentHost.Row (RECORRE),33,8))
                        FECA  = TRIM(MID(HostExplorer.CurrentHost.Row (RECORRE),44,8))
                        ENAC  = TRIM(MID(HostExplorer.CurrentHost.Row (RECORRE),52,10))
                        SINAC = TRIM(MID(HostExplorer.CurrentHost.Row (RECORRE),63,17))
                        
                        IF LEFT(ITEM,3) = "ACC" THEN
                            'XLApp.Cells(RENGLON,60).Value = ETIQ
                            XLApp.Cells(RENGLON,13).Value = ITEM
                            XLApp.Cells(RENGLON,14).Value = NSEC
                            XLApp.Cells(RENGLON,15).Value = CCP
                            XLApp.Cells(RENGLON,16).Value = CCT
                            XLApp.Cells(RENGLON,17).Value = CCA
                            XLApp.Cells(RENGLON,18).Value = TARFA
                            XLApp.Cells(RENGLON,19).Value = FECA
                            XLApp.Cells(RENGLON,20).Value = ENAC
                            XLApp.Cells(RENGLON,21).Value = SINAC
                        END IF

                        IF LEFT(ITEM,3) = "IFR" THEN
                            'XLApp.Cells(RENGLON,60).Value = ETIQ
                            XLApp.Cells(RENGLON,22).Value = ITEM
                            XLApp.Cells(RENGLON,23).Value = NSEC
                            XLApp.Cells(RENGLON,24).Value = CCP
                            XLApp.Cells(RENGLON,25).Value = CCT
                            XLApp.Cells(RENGLON,26).Value = CCA
                            XLApp.Cells(RENGLON,27).Value = TARFA
                            XLApp.Cells(RENGLON,28).Value = FECA
                            XLApp.Cells(RENGLON,29).Value = ENAC
                            XLApp.Cells(RENGLON,30).Value = SINAC
                        END IF

                        IF LEFT(ITEM,3) = "IFN" THEN
                            'XLApp.Cells(RENGLON,60).Value = ETIQ
                            XLApp.Cells(RENGLON,31).Value = ITEM
                            XLApp.Cells(RENGLON,32).Value = NSEC
                            XLApp.Cells(RENGLON,33).Value = CCP
                            XLApp.Cells(RENGLON,34).Value = CCT
                            XLApp.Cells(RENGLON,35).Value = CCA
                            XLApp.Cells(RENGLON,36).Value = TARFA
                            XLApp.Cells(RENGLON,37).Value = FECA
                            XLApp.Cells(RENGLON,38).Value = ENAC
                            XLApp.Cells(RENGLON,39).Value = SINAC
                        END IF

                        IF LEFT(ITEM,3) = "PFR" AND ITEM <> "PFREI" THEN
                            XLApp.Cells(RENGLON,40).Value = ITEM
                            XLApp.Cells(RENGLON,41).Value = NSEC
                            XLApp.Cells(RENGLON,42).Value = CCP
                            XLApp.Cells(RENGLON,43).Value = CCT
                            XLApp.Cells(RENGLON,44).Value = CCA
                            XLApp.Cells(RENGLON,45).Value = TARFA
                            XLApp.Cells(RENGLON,46).Value = FECA
                            XLApp.Cells(RENGLON,47).Value = ENAC
                            XLApp.Cells(RENGLON,48).Value = SINAC
                        END IF
                        IF LEFT(ITEM,3) = "ISP" THEN
                            XLApp.Cells(RENGLON,49).Value = ITEM
                            XLApp.Cells(RENGLON,50).Value = NSEC
                            XLApp.Cells(RENGLON,51).Value = CCP
                            XLApp.Cells(RENGLON,52).Value = CCT
                            XLApp.Cells(RENGLON,53).Value = CCA
                            XLApp.Cells(RENGLON,54).Value = TARFA
                            XLApp.Cells(RENGLON,55).Value = FECA
                            XLApp.Cells(RENGLON,56).Value = ENAC
                            XLApp.Cells(RENGLON,57).Value = SINAC
                        END IF

                       IF (ITEM) = "10RES" THEN
                            XLApp.Cells(RENGLON,58).Value = ITEM
                            XLApp.Cells(RENGLON,59).Value = NSEC
                            XLApp.Cells(RENGLON,60).Value = CCP
                            XLApp.Cells(RENGLON,61).Value = CCT
                            XLApp.Cells(RENGLON,62).Value = CCA
                            XLApp.Cells(RENGLON,63).Value = TARFA
                            XLApp.Cells(RENGLON,64).Value = FECA
                            XLApp.Cells(RENGLON,65).Value = ENAC
                            XLApp.Cells(RENGLON,66).Value = SINAC
                        END IF

                       IF (ITEM) = "10COM" THEN
                            XLApp.Cells(RENGLON,58).Value = ITEM
                            XLApp.Cells(RENGLON,59).Value = NSEC
                            XLApp.Cells(RENGLON,60).Value = CCP
                            XLApp.Cells(RENGLON,61).Value = CCT
                            XLApp.Cells(RENGLON,62).Value = CCA
                            XLApp.Cells(RENGLON,63).Value = TARFA
                            XLApp.Cells(RENGLON,64).Value = FECA
                            XLApp.Cells(RENGLON,65).Value = ENAC
                            XLApp.Cells(RENGLON,66).Value = SINAC
                        END IF

                        
                        
                NEXT RECORRE
                        
                            CAPAG = TRIM(MID(HostExplorer.CurrentHost.Row(23),16,5))
                            IF CAPAG = "AvPág" THEN
                                MyHost.RunCmd( "Roll-Up" )
                                MyHost.WaitPSUpdated iPSUpdateTime, TRUE
                                MyHost.RunCmd( "Reset" )
                            END IF
                
                            contador=contador+1
                                    
                WEND
  
                                   
                        MyHost.RunCmd("Pf1")
                        MyHost.WaitPSUpdated iPSUpdateTime, TRUE
                        MyHost.RunCmd("Reset")                   
             
                     'ELSE
                     '  MyHost.RunCmd( "Reset" )
                     '  MyHost.RunCmd( "Pf1" )   
                     'END IF
  
             ELSE
              
                XLApp.Cells(RENGLON,12).Value = "BAJA"
             
             END IF
     
         END IF

    NEXT RENGLON

 Exit Sub

ErrorCheck:
  if (Err = 440) Then
    Msgbox "The specified session is not running.", 16, "Hummingbird Macro Error"
  End If
  
  Exit Sub

End Sub