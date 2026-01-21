import os
import sys
import importlib.util
import json
import traceback
import inspect
from pathlib import Path


def cargar_y_ejecutar_estados():
    ruta_actual = os.path.dirname(os.path.abspath(__file__))
    ruta_src = os.path.dirname(ruta_actual)
    ruta_estados = os.path.join(ruta_src, "ESTADOS")

    resultados_comb = []

    print(f"Cargando módulos de ESTADOS desde: {ruta_estados}")

    for archivo in Path(ruta_estados).glob("*.py"):
        if archivo.name.startswith("__"):
            continue

        # Nombre del estado inferido desde el nombre del archivo.
        # Ej: 'PUEBLA.py' -> 'PUEBLA', 'NUEVOLEON(FALTA HACER).py' -> 'NUEVOLEON'
        estado_inferido = archivo.stem
        if "(" in estado_inferido:
            estado_inferido = estado_inferido.split("(", 1)[0]
        estado_inferido = estado_inferido.replace("_", " ").strip()

        try:
            spec = importlib.util.spec_from_file_location(archivo.stem, str(archivo))
            module = importlib.util.module_from_spec(spec)
            spec.loader.exec_module(module)
        except Exception:
            print(f"Error importando {archivo.name}:")
            traceback.print_exc()
            continue

        # Buscar la función procesadora (que empieza por 'Procesar')
        funciones_candidatas = []
        for attr_name in dir(module):
            if attr_name.startswith("__"):
                continue
            if attr_name.lower().startswith("procesar"):
                attr = getattr(module, attr_name)
                if callable(attr):
                    funciones_candidatas.append(attr_name)

        funcion_procesar = None
        if funciones_candidatas:
            # Preferimos nombres tipo Procesar_Estado, si existen
            funciones_candidatas.sort(
                key=lambda n: (0 if n.startswith("Procesar") else 1, len(n))
            )
            funcion_procesar = getattr(module, funciones_candidatas[0])

        carpeta = getattr(module, "carpeta", None)
        path_archivo = getattr(module, "path_archivo", None)

        if funcion_procesar:
            print(f"Ejecutando {archivo.name} -> {funcion_procesar.__name__}")
            try:
                sig = inspect.signature(funcion_procesar)
                required_positional = [
                    p
                    for p in sig.parameters.values()
                    if p.kind in (inspect.Parameter.POSITIONAL_ONLY, inspect.Parameter.POSITIONAL_OR_KEYWORD)
                    and p.default is inspect._empty
                ]

                if len(required_positional) == 0:
                    res = funcion_procesar()
                elif len(required_positional) == 1:
                    # Heurística de argumento: carpeta (PDFs por estado) o path_archivo (GTO)
                    if carpeta is not None:
                        res = funcion_procesar(carpeta)
                    elif path_archivo is not None:
                        res = funcion_procesar(path_archivo)
                    else:
                        raise TypeError(
                            f"{funcion_procesar.__name__} requiere 1 argumento pero el módulo no define 'carpeta' ni 'path_archivo'"
                        )
                else:
                    raise TypeError(
                        f"{funcion_procesar.__name__} requiere {len(required_positional)} argumentos; no soportado por el controlador"
                    )

                if res is None:
                    continue

                if isinstance(res, list):
                    for item in res:
                        if isinstance(item, dict):
                            # Relleno centralizado: si algún estado no puso ESTADO, lo agregamos aquí.
                            if not str(item.get("ESTADO", "")).strip():
                                item["ESTADO"] = estado_inferido
                        resultados_comb.append(item)
                else:
                    if isinstance(res, dict):
                        if not str(res.get("ESTADO", "")).strip():
                            res["ESTADO"] = estado_inferido
                    resultados_comb.append(res)

            except Exception:
                print(f"Error al ejecutar {funcion_procesar.__name__} en {archivo.name}:")
                traceback.print_exc()
        else:
            print(f"No se encontró función Procesar en {archivo.name}")

    return resultados_comb


def obtener_resultados_estados(imprimir_json: bool = False):
    """Regresa la lista consolidada de resultados de todos los estados.

    imprimir_json=True imprime el JSON completo al final.
    """
    resultados = cargar_y_ejecutar_estados()
    if imprimir_json:
        print(json.dumps(resultados, indent=4, ensure_ascii=False))
    return resultados


if __name__ == "__main__":
    obtener_resultados_estados(imprimir_json=True)
