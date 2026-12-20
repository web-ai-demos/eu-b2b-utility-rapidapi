FROM python:3.12-slim

WORKDIR /app
COPY RapidAPI_Service/requirements.txt ./requirements.txt
RUN pip install --no-cache-dir -r requirements.txt

COPY AI_Ops_Bot ./AI_Ops_Bot
COPY Apify_Actors/4_eu_eaa_gdpr_compliance_auditor ./Apify_Actors/4_eu_eaa_gdpr_compliance_auditor
COPY Apify_Actors/5_ai_search_visibility_geo_auditor ./Apify_Actors/5_ai_search_visibility_geo_auditor
COPY RapidAPI_Service ./RapidAPI_Service

EXPOSE 8000
CMD ["sh", "-c", "uvicorn RapidAPI_Service.app:app --host 0.0.0.0 --port ${PORT:-8000}"]
