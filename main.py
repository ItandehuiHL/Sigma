from fastapi import FastAPI
from pydantic import BaseModel
from randomGaus import cpk_estudio
from pydantic import BaseModel
from typing import Optional, Literal

class CPKResponse(BaseModel):
    status: Literal["success", "error"]
    message: str
    project: str
    analysis: str
    folder_url: Optional[str] = None
    cpk_image: Optional[str] = None
    imr_image: str
    error: Optional[str] = None

class cpk(BaseModel):
    proyecto: str
    equipo: str
    numero: int
    hoja: int
    upl: float
    lwl: float
    name: str

app = FastAPI()

@app.post("/CPK", response_model=CPKResponse)
def crear_CPK(CPK: cpk):
    try:
        out_r, out_x, cpk_image = cpk_estudio(CPK.upl, CPK.lwl, CPK.name)
        if out_r > 0 and out_x > 0:
            status = "error"
            resultado = f"Estudio erroneo, {out_r} subgrupos fuera de limites en R Chart y {out_x} subgrupos fuera de limite en X Chart"
        elif out_r > 0:
            status = "error"
            resultado = f"Estudio erroneo, {out_r} subgrupos fuera de limites en R Chart"
        elif out_x > 0:
            status = "error"
            resultado = f"Estudio erroneo, {out_x} subgrupos fuera de limites en X Chart"
        else:
            status = "success"
            resultado = "Estudio finalizado satisfactoriamente"
        return CPKResponse(
            status = status,
            message=resultado,
            project=CPK.proyecto,
            analysis="CPK",
            folder_url=None,
            cpk_image=cpk_image
        )

    except Exception as e:
        return CPKResponse(
            message="No fue posible completar el estudio",
            project=CPK.proyecto,
            analysis="CPK",
            folder_url=None,
            error=str(e)
        )

    # return {lwl, uwl, f"Proyecto: {CPK.proyecto}, equipo: {CPK.equipo}{CPK.numero}, hoja:{CPK.hoja}"}

#print(crear_CPK)