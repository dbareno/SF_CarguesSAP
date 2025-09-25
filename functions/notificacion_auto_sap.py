from functions.consulta_power_app import BdPowerApp
import threading
import pandas as pd
import win32com.client  # Para acceder a SAP y ejecuta el script
import psutil  # Para verificar apps abiertas
import os
import time

# Esta clase se encarga de realizar la lectura de la base de datos transicional resultante de
# la powerapp de desaireación, para luego ejecutar de manera automática todas las notificaciones
# de las ordenes para el puesto de trabajo 15EMBOL KeyModel DESAIRE.


class AutoSap:

    def __init__(self):
        self.self_papp = BdPowerApp()
        self.df_sin_cargar = pd.DataFrame(
            BdPowerApp.piezas_sin_cargar(self.self_papp)
        )
        if self.df_sin_cargar.empty:
            raise ValueError(
                "No hay piezas sin cargar en SAP."
            )  #Excepción para detener la ejecución

    def sap_app_verification(self):
        for process in psutil.process_iter(["name"]):
            if (
                process.info["name"]
                and "saplogon.exe".lower() in process.info["name"].lower()
            ):
                return True
        return False

    def sap_connection_login(self):
        SapGuiAuto = win32com.client.GetObject("SAPGUI")
        application = SapGuiAuto.GetScriptingEngine
        connection = application.OpenConnection("AGP PRD", True)
        self.session = connection.Children(0)
        return self.session
        # Esta función retorna un objeto que da acceso de todas las ventanas abiertas de sap al script para iniciar sesion

    def start_sap(self):
        # Verificar si SAP ya está en ejecución
        if self.sap_app_verification():
            print("SAP ya iniciado, cerrándolo y reiniciándolo...")
            self.close_sap()  # Cerrar SAP antes de reiniciar
            time.sleep(10)  # Esperar un poco para asegurarse de que se cerró correctamente

        # Iniciar SAP
        os.startfile(r"C:\Program Files (x86)\SAP\FrontEnd\SapGui\saplogon.exe")  
        time.sleep(10)  # Dar tiempo para que se inicie

        # Conectar y hacer login
        self.sap_connection_login()
        self.session.findById("wnd[0]").maximize()
        self.session.findById("wnd[0]/usr/txtRSYST-BNAME").text = "DBARENO"
        self.session.findById("wnd[0]/usr/pwdRSYST-BCODE").text = "Dbareno11."
        self.session.findById("wnd[0]/usr/pwdRSYST-BCODE").setFocus()
        self.session.findById("wnd[0]/usr/pwdRSYST-BCODE").caretPosition = 8
        self.session.findById("wnd[0]").sendVKey(0)

    
    def close_sap(self):
        #Cierra todas las instancias de SAP Logon si están abiertas
        for process in psutil.process_iter(attrs=['pid', 'name']):
            try:
                if "saplogon.exe" in process.info['name'].lower():
                    print(f"Cerrando proceso SAP: {process.info['pid']}")
                    os.kill(process.info['pid'], 9)  # Fuerza el cierre del proceso
            except (psutil.NoSuchProcess, psutil.AccessDenied, psutil.ZombieProcess):
                pass
        
    def sap_connection(self):
        SapGuiAuto = win32com.client.GetObject("SAPGUI")
        application = SapGuiAuto.GetScriptingEngine
        connection = application.Children(0)
        self.session = connection.Children(0)
        return self.session
        # Esta función retorna un objeto que da acceso de todas las ventanas abiertas de sap al script luego de iniciar sesion

    def seleccionar_trx(self):
        self.session.findById("wnd[0]").maximize()
        self.session.findById("wnd[0]/tbar[0]/okcd").text = (
            "ZPPP0002"  # llena el campo de la transacción
        )
        self.session.findById(
            "wnd[0]/tbar[0]/btn[0]"
        ).press()  # Presiona ejecutar (se puede oprimir enter tambien)

    def seleccion_pto_trabajo(self, id_operario):
        self.session.findById("wnd[0]/usr/ctxtP_WERKS").text = "CO01"
        self.session.findById("wnd[0]/usr/ctxtP_ARBPL").text = "06CURVAD"
        self.session.findById("wnd[0]/usr/ctxtP_PERNR").text = (
            f"{id_operario}"  # Variable para id por operario
        )
        self.session.findById("wnd[0]/usr/ctxtP_PERNR").setFocus()
        self.session.findById("wnd[0]/usr/ctxtP_PERNR").caretPosition = 8
        self.session.findById(
            "wnd[0]/tbar[1]/btn[8]"
        ).press()  # Primer click a ejecutar
        self.session.findById(
            "wnd[0]/tbar[1]/btn[8]"
        ).press()  # Segundo click a ejecutar, da ingreso a nueva ventana

    def crear_notificacion_pieza_desaire(self, pieza, operacion, horno):
        self.session.findById(
            "wnd[0]/tbar[1]/btn[5]"
        ).press()  # Click agregar registros
        self.session.findById("wnd[1]/usr/ctxtZPPE_NOTIF_ADDREG-AUFNR").text = (
            f"{pieza}"
        )
        self.session.findById("wnd[1]/usr/txtZPPE_NOTIF_ADDREG-VORNR").text = (
            f"{operacion}"
        )
        self.session.findById("wnd[1]/usr/ctxtZPPE_NOTIF_ADDREG-EQUNR").text = (
            f"{horno}"
        )
        self.session.findById("wnd[1]/usr/txtZPPE_NOTIF_ADDREG-VORNR").setFocus()
        self.session.findById("wnd[1]/usr/txtZPPE_NOTIF_ADDREG-VORNR").caretPosition = 4
        self.session.findById(
            "wnd[1]/tbar[0]/btn[0]"
        ).press()  # Da click a confimar enviar registro
        #self.session.findById("wnd[0]").sendVKey(0)  # Presiona enter
        self.session.findById("wnd[1]/tbar[0]/btn[12]").press() #Cierra ventana notifiacion

    def guardar_notificaciones(self):
        self.session.findById("wnd[0]/tbar[0]/btn[11]").press()  # Clickea guardar
        self.session.findById(
            "wnd[1]/usr/btnBUTTON_1"
        ).press()  # Confirma click guardar
        self.session.findById(
            "wnd[1]/tbar[0]/btn[0]"
        ).press()  # Click a confirmar log de ejecución
        self.session.findById(
            "wnd[0]/tbar[0]/btn[15]"
        ).press()  # Click a flecha arriba amarilla regresar
        self.session.findById(
            "wnd[0]/tbar[0]/btn[15]"
        ).press()  # Click a flecha arriba amarilla para salir de trx

    def salir_sistema(self):
        self.session.findById("wnd[0]/mbar/menu[4]/menu[11]").select()
        self.session.findById("wnd[1]/usr/btnSPOP-OPTION1").press()

    def ejecutar(self):
            self.start_sap()
            self.sap_connection()
            for id_operario in self.df_sin_cargar["Id_operario"].unique():
                self.seleccionar_trx()
                self.seleccion_pto_trabajo(id_operario)

                piezas = self.df_sin_cargar[self.df_sin_cargar["Id_operario"] == id_operario]
                primary_keys = piezas["id"].tolist()

                for _, pieza in piezas.iterrows():
                    self.crear_notificacion_pieza_desaire(
                        pieza=pieza["Orden"],
                        operacion=pieza["Operacion"],
                        horno=pieza["Horno"]
                    )

                # ---- Watchdog: kill SAP if guardar_notificaciones tarda > 60 s ----
                timeout_sec = 60

                def _kill_sap():
                    try:
                        print(f"[WARN] guardar_notificaciones excedió {timeout_sec}s. Cerrando SAP de forma forzada.")
                        self.close_sap()
                    except Exception as e:
                        print(f"[WARN] Falló cierre forzado de SAP: {e}")

                killer = threading.Timer(timeout_sec, _kill_sap)

                try:
                    killer.start()
                    self.guardar_notificaciones()  #puede quedarse bloqueado visualmente
                except Exception as e:
                    #Captura cualquier error durante el guardado
                    print(f"[ERROR] guardar_notificaciones lanzó excepción: {e}")
                finally:
                    #Detén el watchdog si terminó antes del timeout
                    if killer.is_alive():
                        killer.cancel()

                    #Espera breve si se cerró SAP para liberar el proceso antes de continuar
                    time.sleep(2)

                    #Ejecuta SIEMPRE la actualización en BD aunque SAP se haya cerrado por fuerza
                    try:
                        BdPowerApp().modificar_estado_cargue_sap(primary_keys)
                    except Exception as e:
                        print(f"[ERROR] No se pudo actualizar estado en BD: {e}")

            # Intenta salir limpiamente al final
            try:
                self.salir_sistema()
            except Exception:
                pass
            self.close_sap()
