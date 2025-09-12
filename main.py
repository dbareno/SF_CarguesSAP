from data_loader.importer import *

def main(opcion):
    if opcion == "SAP":
        cargue = AutoSap()
        cargue.ejecutar()
        pass 

if __name__ == "__main__":
    opcion = sys.argv[1]
    main(opcion)