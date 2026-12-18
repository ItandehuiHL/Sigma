from fastapi import FastAPI
from pydantic import BaseModel
from randomGaus import cpk_estudio, imr_estudio
from pydantic import BaseModel
from typing import Optional, Literal

class CPKResponse(BaseModel):
    status: Literal["success", "error"]
    message: str
    cpk: Optional[float] = None
    ppk: Optional[float] = None
    p_value: Optional[float] = None
    #folder_url: Optional[str] = None
    cpk_image: Optional[str] = None
    imr_image: Optional[str] = None
    error: Optional[str] = None

class cpk(BaseModel):
    proyecto: str
    equipo: str
    linea: str
    numero: int
    upl: float
    lwl: float
    name: str

app = FastAPI()

@app.post("/CPK", response_model=CPKResponse)
def crear_CPK(CPK: cpk):
    try:
        ppk, cpk, p_value, out_r, out_x, cpk_image = cpk_estudio(CPK.upl, CPK.lwl, CPK.name+"_cpk.png")
        out_i, out_m, imr_image = imr_estudio(CPK.upl, CPK.lwl, CPK.name+"_imr.png")
        
        if out_r > 0 or out_x > 0 or out_i > 0 or out_m > 0:
            status = "error"
            resultado = f"Estudio erroneo, {out_r} subgrupos fuera de limites en R Chart, {out_x} subgrupos fuera de limite en X Chart, {out_i} valores fuera de limite en I Chart, {out_m} valores fuera de limite en M Chart"
        elif p_value < 0.05:
            status = "error"
            resultado = f"Estudio erroneo, los datos no siguen una distribución normal (p-value: {p_value})"
        elif cpk < 1.67:
            status = "error"
            resultado = f"Estudio erroneo, el valor de CPK es menor a 1 (CPK: {cpk})"
        elif ppk < 1.67:
            status = "error"
            resultado = f"Estudio erroneo, el valor de PPK es menor a 1 (PPK: {ppk})"
        else:
            status = "success"
            resultado = "Estudio finalizado satisfactoriamente"

        return CPKResponse(
            status = status,
            message=resultado,
            cpk=cpk,
            ppk=ppk,
            p_value=p_value,
            cpk_image=cpk_image,
            imr_image=imr_image
        )

    except Exception as e:
        return CPKResponse(
            status="error",
            message="No fue posible completar el estudio",
            #folder_url=None,
            cpk=0.0,
            ppk=0.0,
            p_value=0.0,
            cpk_image=None,
            imr_image=None,
            error=str(e)
        )

    # return {lwl, uwl, f"Proyecto: {CPK.proyecto}, equipo: {CPK.equipo}{CPK.numero}, hoja:{CPK.hoja}"}

#print(crear_CPK)