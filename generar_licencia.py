# generar_licencia.py
from licencia import ControlLicencia
import argparse

def main():
    parser = argparse.ArgumentParser(description="Generar archivo de licencia (.key)")
    parser.add_argument("nombre_aplicativo", help="Nombre del aplicativo (ej: ValidadorRips)")
    parser.add_argument("dias", nargs="?", type=int, default=90,
                        help="Días de validez (default: 5)")
    parser.add_argument("-u", "--uuid", dest="uuid", help="UUID del equipo (opcional). Si se pasa, la licencia se generará atada a este UUID.")
    args = parser.parse_args()

    control = ControlLicencia(args.nombre_aplicativo)
    resultado = control.generar_licencia(dias_validez=args.dias, uuid_equipo=args.uuid)
    print(resultado)

    valido, mensaje = control.verificar_licencia()
    print(f"\nEstado: {mensaje}")

if __name__ == "__main__":
    main()
