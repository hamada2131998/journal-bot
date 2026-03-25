import pandas as pd
import io

def parse_file(file_bytes: bytes, data_type: str) -> dict:
    try:
        df = pd.read_excel(io.BytesIO(file_bytes))
        df.columns = [str(c).strip() for c in df.columns]
        # تحويل القيم غير القابلة للتسلسل
        records = []
        for r in df.fillna("").to_dict(orient="records"):
            clean = {}
            for k, v in r.items():
                if hasattr(v, 'item'):
                    v = v.item()
                clean[str(k)] = str(v) if not isinstance(v, (int, float, str, bool)) else v
            records.append(clean)
        return {"rows": records, "columns": list(df.columns), "count": len(records)}
    except Exception as e:
        return {"error": str(e), "rows": [], "count": 0}
