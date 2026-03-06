# Databricks notebook source
# MAGIC %md
# MAGIC # Install packages

# COMMAND ----------

# MAGIC %pip install -r requirements.txt

# COMMAND ----------

dbutils.library.restartPython()

# COMMAND ----------

# Standard Library Imports
import os  # File system operations
import io
import re

# Data Handling
import numpy as np  # Numerical computations
import pandas as pd  # Data manipulation

# API requests
import requests

# Excel & File Handling
import openpyxl  # Read/write Excel files
import xmltodict  # Convert XML to Python dictionaries

# Read configuration file in TOML format
import tomli
with open("config_LACRO.toml", mode="rb") as fp:
    config = tomli.load(fp)

# COMMAND ----------

dbfs_folder = os.path.join(config["folders"]["dbfs_root_folder"], config["region"]["office"])
raw_path = os.path.join(config["folders"]["data_out"], config["data_out_subfolders"]["raw"])
trans_path = os.path.join(config["folders"]["data_out"], config["data_out_subfolders"]["trans"])

# COMMAND ----------

# Country codes
country_codes_filename = os.path.join(config["folders"]["main"], config["folders"]["aux_files"], config["filenames"]["country_codes"])

# read country codes equivalence from DBFS
country_codes_df = pd.read_csv(country_codes_filename, sep=";")

# Filter UNICEF RO
country_codes_df = country_codes_df.loc[country_codes_df["Region Code"] == config["region"]["office"]]

# Convert columns directly to NumPy arrays
country_codes_3 = country_codes_df['ISO 3-Code'].values
country_codes_2 = country_codes_df['ISO 2-Code'].values
country_codes_m49 = country_codes_df['M49 Code'].astype(str).values

# Adding regional codes of interest for UNICEF LACRO
reg_codes_Helix_filename = os.path.join(config["folders"]["main"], config["folders"]["aux_files"], config["aux_files_subfolders"]["reg_codes"], config["filenames"]["region_codes_Helix"])
reg_codes_WHO_filename = os.path.join(config["folders"]["main"], config["folders"]["aux_files"], config["aux_files_subfolders"]["reg_codes"], config["filenames"]["region_codes_WHO"])

# Load allowed codes including countries and regions
geo_codes_filename = os.path.join(config["folders"]["main"], config["folders"]["aux_files"], config["aux_files_subfolders"]["codelists"], config["filenames"]["geo_codelist"])
geo_codes_df = pd.read_csv(geo_codes_filename)
geo_codes = geo_codes_df['Id'].values

# COMMAND ----------

# import csv # Quoting in Pandas`

# SAVE to CSV
# Default
# quoting=None, quotechar='"', doublequote=True, escapechar=None
# May be need to change to non-default (unclear if it is not the default since in argumento and docstring is different)
# .to_csv(quoting=csv.QUOTE_MINIMAL)

# READ CSV
# Default
# quoting=0 (csv.QUOTE_MINIMAL), quotechar='"', doublequote=True, escapechar=None
# .read_csv(quoting=csv.QUOTE_MINIMAL)

# if file_ext == ".csv":
#     dest_dsd_df = pd.concat(
#         [pd.read_csv(os.path.join(dbfs_folder, trans_path, f), sep=sep, quotechar='"', doublequote=True, dtype=str) for f in files_trans],
#         ignore_index=True
#     )
# elif file_ext == ".xlsx":
#     dest_dsd_df = pd.concat(
#         [pd.read_excel(os.path.join(dbfs_folder, trans_path, f), dtype=str) for f in files_trans],
#         ignore_index=True
#     )

########################

# if file_ext == ".csv":
#     dest_dsd_df.to_csv(os.path.join(dbfs_folder, trans_path, etl_out_file + file_ext), sep=sep, index=False)
# elif file_ext = ".xlsx":
#     dest_dsd_df.to_excel(os.path.join(dbfs_folder, trans_path, etl_out_file + file_ext), index=False)

# zf.write(os.path.join(dbfs_folder, trans_path, etl_out_file + file_ext), etl_out_file + file_ext)

# COMMAND ----------

# MAGIC %md
# MAGIC # Check possible separator
# MAGIC Define a new possible separator to use and check if it is present in indicator files contained in `data_out/data_raw/`

# COMMAND ----------

# new_sep = "," #",", ".", ";", "\t", "|", "!", "?", "-", "@", "#", "+", "^", "&", "*" (only 1 indicator with 1), "="
# # All other separators listed above here are present, including uncommon "\t" and "|" within fields (e.g. notes).
# # "_"
# # This cannot be a separator since used for codelists like _T, _U, etc...
# # Possible separators that are not present:
# # "!", "@", "^"

# dict_files_new_sep_count = {}
# for f in os.listdir(os.path.join(dbfs_folder, raw_path)):
#     if f.endswith(".csv"):
#       f_filepath = os.path.join(dbfs_folder, raw_path, f)
#       with open(f_filepath, "r") as fr:
#         new_sep_count = []
#         for line in fr:
#             new_sep_count.append(line.count(new_sep))
#         dict_f_new_sep_count = {k:new_sep_count.count(k) for k in set(new_sep_count)}
#         dict_files_new_sep_count[f.split(".")[0]] = dict_f_new_sep_count

# # sel_ind_code = "EDU_SDG_YOUTH_NEET"
# sel_ind_code = "PT_VC_SNS_WALN"
# for ind_code, v in dict_files_new_sep_count.items():
#     # If the key of v is 0 count, and that's the only case, then new_sep is not found
#     if not ((len(v) == 1) and (0 in v.keys())):
#         if ind_code == sel_ind_code:
#             print(ind_code)
#             print(v)
#             print()

# COMMAND ----------

# # year range
# year_ini = 1950
# year_end = 2026

# # parameters: API-SDMX request dataflow from UN-SDG
# sdg_api_params = {"startPeriod": str(year_ini), "endPeriod": str(year_end)}
# # parameters: API-SDMX request dataflow from Helix
# helix_api_params = {**sdg_api_params, "locale": "en"}

# # parameters: web scrape UN treaties
# un_web_params = {
#     "src": "TREATY",
#     "clang": "_en",
# }

# # API headers (compress response)
# compress_header = {"Accept-Encoding": "gzip"}
# # API headers for SDMX type API sources (desired format)
# sdmx_headers = {
#     **compress_header,
#     "Accept": "application/vnd.sdmx.data+csv;version=1.0.0",
# }

# #

# api_params = sdg_api_params 

# api_headers = sdmx_headers

# api_address = "https://data.un.org/ws/rest/data/DF_SDG_GLH/..VC_SNS_WALN_DRK.660+28+32+52+84+68+76+92+152+170+188+192+212+214+218+222+308+320+328+332+340+388+484+500+558+591+600+604+659+662+670+740+780+796+858+862..........."

# # Request indicator raw data
# indicator_raw = safe_api_request(api_address, api_params, api_headers)

# if indicator_raw:
#     # Get content disposition header
#     content_disposition = indicator_raw.headers.get("Content-Disposition")

#     # Prepare reader buffer
#     buffer_read = BufferedReader(
#         BytesIO(
#             gzip.decompress(indicator_raw.content)
#             if content_disposition and "gz" in content_disposition
#             else indicator_raw.content
#         )
#     )
#     print(buffer_read.read())

# COMMAND ----------

# df_test = pd.read_csv("/dbfs/FileStore/Helix/etls/ROs/LACRO/data_out/data_raw/EDU_SDG_YOUTH_NEET.csv", quotechar='"', sep="|", low_memory=False)

# # df_test = pd.read_csv("test.csv", quotechar='"', sep="|")

# # df_test = pd.read_csv("/dbfs/FileStore/Helix/etls/ROs/LACRO/data_out/data_raw/PT_VC_SNS_WALN.csv", quotechar='"', sep="|", low_memory=False)

# # df_test = pd.read_csv("/dbfs/FileStore/Helix/etls/ROs/LACRO/data_out/data_raw/SG_LGL_GENEQVAW.csv", quotechar='"', sep="|")

# # df_test = pd.read_csv("/dbfs/FileStore/Helix/etls/ROs/LACRO/data_out/data_raw/EDU_SDG_YOUTH_NEET.csv", quotechar='"', sep="|")

# COMMAND ----------

# # sel_ind_code = "EDU_SDG_YOUTH_NEET"
# sel_ind_code = "PT_VC_SNS_WALN"
# for f in os.listdir(os.path.join(dbfs_folder, raw_path)):
#     if f.endswith(".csv"):
#       if sel_ind_code in f:
#         f_filepath = os.path.join(dbfs_folder, raw_path, f)
#         with open(f_filepath, "r") as fr:
#           for line in fr:
#             if '"' in line:
#               print(line)

# COMMAND ----------

#  'Dealing with indicator: EDU_SDG_YOUTH_NEET',
#  'ERROR: ParserError',
#  'URL: /dbfs/FileStore/Helix/etls/ROs/LACRO/data_out/data_raw/EDU_SDG_YOUTH_NEET.csv',
#  'DETAILS: Error tokenizing data. C error: Expected 19 fields in line 1052, saw 20\n',

#   'Dealing with indicator: EC_YOUTH_UNE_RT',
#  'ERROR: ParserError',
#  'URL: /dbfs/FileStore/Helix/etls/ROs/LACRO/data_out/data_raw/EC_YOUTH_UNE_RT.csv',
#  'DETAILS: Error tokenizing data. C error: Expected 20 fields in line 6975, saw 21\n',
#  'Dealing with indicator: EC_EAP_RT',
#  'ERROR: ParserError',
#  'URL: /dbfs/FileStore/Helix/etls/ROs/LACRO/data_out/data_raw/EC_EAP_RT.csv',
#  'DETAILS: Error tokenizing data. C error: Expected 20 fields in line 776, saw 21\n',

# COMMAND ----------

# MAGIC %md
# MAGIC # Number of indicators with regional aggregates

# COMMAND ----------

## The below will contain duplicates
# df_reg_only_codes = pd.concat([pd.read_csv(os.path.join("aux_files/regional_codes", fn)) for fn in os.listdir("aux_files/regional_codes")], ignore_index=True)
df_geo_codes = pd.read_csv("aux_files/codelists/CL_LACRO_REF_AREAS_with_regions.csv")

# Country codes
country_codes_filename = os.path.join(config["folders"]["main"], config["folders"]["aux_files"], config["filenames"]["country_codes"])

# read country codes equivalence from DBFS
country_codes_df = pd.read_csv(country_codes_filename, sep=";")

# Filter UNICEF RO
country_codes_df = country_codes_df.loc[country_codes_df["Region Code"] == config["region"]["office"]]

# Convert columns directly to NumPy arrays
country_codes_3 = country_codes_df['ISO 3-Code'].values

# Removing custom aggregates for countries in codelist
codes_to_rm = ["CENTRAL_AMERICA", "SOUTH_AMERICA", "ECA_MCO", "CARIBBEAN"]
df_reg_codes = df_geo_codes.drop(df_geo_codes.loc[df_geo_codes["code"].isin(codes_to_rm)].index)
df_reg_codes = df_reg_codes.loc[(~ df_reg_codes["code"].isin(country_codes_3))]
df_reg_codes = df_reg_codes.loc[(~ df_reg_codes["parent_id"].isin(codes_to_rm))]
df_reg_codes

# COMMAND ----------

# Get all transformed CSV files (excluding TMEE files)
files_trans = [
    file for file in os.listdir(os.path.join(dbfs_folder, trans_path))
    if file.endswith(".csv") and not ((config["filenames"]["etl_out"] in file) | (config["filenames"]["last_uploaded_data"] in file))
]

# pandas concat
dest_dsd_df = pd.concat(
    [pd.read_csv(os.path.join(dbfs_folder, trans_path, f), dtype=str) for f in files_trans],
    ignore_index=True
    )

dest_dsd_df_reg_codes = dest_dsd_df.loc[dest_dsd_df["REF_AREA"].isin(df_reg_codes["code"])]

dest_dsd_df_reg_codes = dest_dsd_df_reg_codes.drop_duplicates(subset=["REF_AREA", "INDICATOR"])

df_reg_codes_count_ind = dest_dsd_df_reg_codes.groupby("REF_AREA")["INDICATOR"].count().to_frame().reset_index()
df_reg_codes_count_ind = df_reg_codes_count_ind.rename(columns={"INDICATOR": "indicators_count"})

df_reg_codes_count_ind_info = pd.merge(df_reg_codes_count_ind, df_reg_codes[["code", "name"]], left_on="REF_AREA", right_on="code", how="outer")
# df_reg_codes_count_ind_info = df_reg_codes_count_ind_info.drop(columns = ["code"])

df_reg_codes_count_ind_info = df_reg_codes_count_ind_info.drop(columns=["REF_AREA"])

name_col = df_reg_codes_count_ind_info.pop("code")
df_reg_codes_count_ind_info.insert(0, name_col.name, name_col)

df_reg_codes_count_ind_info = df_reg_codes_count_ind_info.sort_values(by="indicators_count", ascending=False)
display(df_reg_codes_count_ind_info)

# COMMAND ----------

# MAGIC %md
# MAGIC # Duplicated entries for indicators

# COMMAND ----------

df_raw = pd.read_csv("/dbfs/FileStore/Helix/etls/ROs/LACRO/data_out/data_raw/CR_VC_VOV_GDSD.csv")
display(df_raw)

query_filter = ["REF_AREA == 68", "TIME_PERIOD == 2023", "SEX == '_T'", "AGE == '_T'", "URBANISATION == '_T'", "INCOME_WEALTH_QUANTILE == '_T'"]

df_raw.query("&".join(query_filter))

# COMMAND ----------

# MAGIC %md
# MAGIC # Indicator DM_COMP_POP with no _T as would be expected

# COMMAND ----------

df_pop_tot_age = pd.read_csv(os.path.join(dbfs_folder, raw_path, "DM_POP_TOT_AGE.csv"), dtype='str')
df_pop_tot_age

# COMMAND ----------

df_comp_pop = pd.read_csv(os.path.join(dbfs_folder, raw_path, "DM_COMP_POP.csv"), dtype='str')

print((df_comp_pop["AGE"] == "_T").sum())
print(df_comp_pop["AGE"].unique())

display(df_comp_pop)

# COMMAND ----------

df_pop_tot_age = pd.read_csv(os.path.join(dbfs_folder.replace("LACRO", "ECARO"), raw_path, "DM_POP_TOT_AGE.csv"), dtype='str')

df_comp_pop = pd.read_csv(os.path.join(dbfs_folder.replace("LACRO", "ECARO"), raw_path, "DM_COMP_POP.csv"), dtype='str')

print((df_pop_tot_age["AGE:Current age"] == "_T: Total").sum())
# print((df_comp_pop["AGE"] == "_T").sum())

# # cond = ["REF_AREA == 'AIA'", "TIME_PERIOD == '2020'", "AGE == '_T'"]
# cond = ["REF_AREA == 'TKM'", "TIME_PERIOD == '2023'", "AGE == '_T'"]
print((df_comp_pop["AGE"] == "_T").sum())
print(df_comp_pop["AGE"].unique())

cond = ["DATA_SOURCE.str.startswith('United Nations')", "AGE == '_T'"]

df_comp_pop.query("&".join(cond))

# COMMAND ----------

df_pop_tot_age = pd.read_csv(os.path.join(dbfs_folder.replace("LACRO", "ECARO"), trans_path, "DM_POP_TOT_AGE.csv"), dtype='str')

df_comp_pop = pd.read_csv(os.path.join(dbfs_folder.replace("LACRO", "ECARO"), trans_path, "DM_COMP_POP.csv"), dtype='str')

print((df_pop_tot_age["AGE"] == "_T").sum())
# print((df_comp_pop["AGE"] == "_T").sum())

# # cond = ["REF_AREA == 'AIA'", "TIME_PERIOD == '2020'", "AGE == '_T'"]
# cond = ["REF_AREA == 'TKM'", "TIME_PERIOD == '2023'", "AGE == '_T'"]
print((df_comp_pop["AGE"] == "_T").sum())
print(df_comp_pop["AGE"].unique())

cond = ["DATA_SOURCE.str.startswith('United Nations')", "AGE == '_T'"]

df_comp_pop.query("&".join(cond))

# COMMAND ----------

df_pop_tot_age = pd.read_csv(os.path.join(dbfs_folder, raw_path, "DM_POP_TOT_AGE.csv"), dtype='str')

df_comp_pop = pd.read_csv(os.path.join(dbfs_folder, raw_path, "DM_COMP_POP.csv"), dtype='str')

print((df_pop_tot_age["AGE:Current age"] == "_T: Total").sum())
# print((df_comp_pop["AGE"] == "_T").sum())

# # cond = ["REF_AREA == 'AIA'", "TIME_PERIOD == '2020'", "AGE == '_T'"]
# cond = ["REF_AREA == 'TKM'", "TIME_PERIOD == '2023'", "AGE == '_T'"]
print((df_comp_pop["AGE"] == "_T").sum())
print(df_comp_pop["AGE"].unique())

cond = ["DATA_SOURCE.str.startswith('United Nations')", "AGE == '_T'"]

df_comp_pop.query("&".join(cond))

# COMMAND ----------

# MAGIC %md
# MAGIC # Compare total population vs sum of age disaggregated
# MAGIC Using total population from IDW (in DM dataflow is DM_POP_TOT) and age disaggregated population (in UNPD_DEMOGRAPHY dataflow from IDW, there is only that one indicator)

# COMMAND ----------

# MAGIC %run ./extraction/data_extraction

# COMMAND ----------

# year range
year_ini = 1950
year_end = 2026

# parameters: API-SDMX request dataflow from UN-SDG
sdg_api_params = {"startPeriod": str(year_ini), "endPeriod": str(year_end)}
# parameters: API-SDMX request dataflow from Helix
helix_api_params = {**sdg_api_params, "locale": "en"}

# parameters: web scrape UN treaties
un_web_params = {
    "src": "TREATY",
    "clang": "_en",
}

# API headers (compress response)
compress_header = {"Accept-Encoding": "gzip"}
# API headers for SDMX type API sources (desired format)
sdmx_headers = {
    **compress_header,
    "Accept": "application/vnd.sdmx.data+csv;version=1.0.0",
}

# COMMAND ----------

api_address = wrap_api_address(
        "Helix",
        "sdmx",
        "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNPD_DEMOGRAPHY/",
        "DM_POP_TOT_AGE",
        country_codes_3
    )

api_address_mod = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNPD_DEMOGRAPHY/AIA+ATG+ARG+BRB+BLZ+BOL+BRA+VGB+CHL+COL+CRI+CUB+DMA+DOM+ECU+SLV+GRD+GTM+GUY+HTI+HND+JAM+MEX+MSR+NIC+PAN+PRY+PER+KNA+LCA+VCT+SUR+TTO+TCA+URY+VEN.DM_POP_TOT_AGE..."

r = safe_api_request(api_address_mod, helix_api_params, sdmx_headers)


df_test = pd.read_csv(io.BytesIO(r.content))
filtering = ["`SEX:Sex` == '_T: Total'", "`RESIDENCE:Residence` == '_T: Total'"]
df_test = df_test.query("&".join(filtering))
df_test

df_grouped = df_test.groupby(["REF_AREA:Geographic area", "TIME_PERIOD:Time period"])["OBS_VALUE:Observation value"].sum()*1000
df_grouped = df_grouped.reset_index()

# COMMAND ----------

api_address_pop_tot = wrap_api_address(
        "Helix",
        "sdmx",
        "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNICEF,DM,1.0/",
        "DM_POP_TOT",
        country_codes_3
    )

api_address_pop_tot_mod = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNICEF,DM,1.0/AIA+ATG+ARG+BRB+BLZ+BOL+BRA+VGB+CHL+COL+CRI+CUB+DMA+DOM+ECU+SLV+GRD+GTM+GUY+HTI+HND+JAM+MEX+MSR+NIC+PAN+PRY+PER+KNA+LCA+VCT+SUR+TTO+TCA+URY+VEN.DM_POP_TOT..."

r_pop_tot = safe_api_request(api_address_pop_tot_mod, helix_api_params, sdmx_headers)

df_pop_tot = pd.read_csv(io.BytesIO(r_pop_tot.content))

df_pop_tot["OBS_VALUE:Observation Value"] = df_pop_tot["OBS_VALUE:Observation Value"]*1000

filtering = ["`SEX:Sex` == '_T: Total'", "`RESIDENCE:Residence` == '_T: Total'"]
df_pop_tot = df_pop_tot.query("&".join(filtering))

df_merged = pd.merge(df_grouped, df_pop_tot, on = ["REF_AREA:Geographic area", "TIME_PERIOD:Time period"])
df_merged = df_merged.rename(columns = {"OBS_VALUE:Observation value":"pop_agg", 'OBS_VALUE:Observation Value':'pop'})
df_merged["pct_diff_pop"] = 100*(df_merged["pop_agg"] - df_merged["pop"])/df_merged["pop"]
print(df_merged["pct_diff_pop"].min())
print(df_merged["pct_diff_pop"].max())

# COMMAND ----------

df_merged

# COMMAND ----------

df_merged.query("&".join(["`REF_AREA:Geographic area` == 'AIA: Anguilla'", "`TIME_PERIOD:Time period` in [1990,1995]"]))

# COMMAND ----------

df_test.query("&".join(["`REF_AREA:Geographic area` == 'AIA: Anguilla'", "`TIME_PERIOD:Time period` == 1990"]))

# COMMAND ----------

# MAGIC %md
# MAGIC # Compare under 5 years old population

# COMMAND ----------

u5yr = ["Y0: Under 1 year old", "Y01: 1 year old", "Y02: 2 years old", "Y03: 3 years old", "Y04: 4 years old"]

df_fil_u5 = df_test.loc[df_test["AGE:Current age"].isin(u5yr)]

df_fil_u5 = df_fil_u5.query("&".join(filtering))

df_pop_agg_u5 = df_fil_u5.groupby(["REF_AREA:Geographic area", "TIME_PERIOD:Time period"])["OBS_VALUE:Observation value"].sum()*1000
df_pop_agg_u5 = df_pop_agg_u5.reset_index()

# COMMAND ----------

api_address_pop_u5 = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNICEF,DM,1.0/AIA+ATG+ARG+BRB+BLZ+BOL+BRA+VGB+CHL+COL+CRI+CUB+DMA+DOM+ECU+SLV+GRD+GTM+GUY+HTI+HND+JAM+MEX+MSR+NIC+PAN+PRY+PER+KNA+LCA+VCT+SUR+TTO+TCA+URY+VEN.DM_POP_U5..."

r_pop_u5 = safe_api_request(api_address_pop_u5, helix_api_params, sdmx_headers)

df_pop_u5 = pd.read_csv(io.BytesIO(r_pop_u5.content))

df_pop_u5 = df_pop_u5.query("&".join(filtering))
df_pop_u5["OBS_VALUE:Observation Value"] = df_pop_u5["OBS_VALUE:Observation Value"]*1000

# df_pop_tot["OBS_VALUE:Observation Value"] = df_pop_tot["OBS_VALUE:Observation Value"]*1000
# df_pop_u5 = df_pop_u5.query("&".join(["`REF_AREA:Geographic area` == 'AIA: Anguilla'", "`TIME_PERIOD:Time period` == 1990"]))

df_merged_u5 = pd.merge(df_pop_agg_u5, df_pop_u5, on = ["REF_AREA:Geographic area", "TIME_PERIOD:Time period"])
df_merged_u5 = df_merged_u5.rename(columns = {"OBS_VALUE:Observation value":"pop_agg", 'OBS_VALUE:Observation Value':'pop'})
df_merged_u5
## Exceptional case when they are exactky equal
# df_merged_u5.query("&".join(["`REF_AREA:Geographic area` == 'AIA: Anguilla'", "`TIME_PERIOD:Time period` == 1990"]))

df_merged_u5["pct_diff_pop"] = 100*(df_merged_u5["pop_agg"] - df_merged_u5["pop"])/df_merged_u5["pop"]
print(df_merged_u5["pct_diff_pop"].min())
print(df_merged_u5["pct_diff_pop"].max())

df_merged_u5

# COMMAND ----------

# MAGIC %md
# MAGIC ---

# COMMAND ----------

# MAGIC %md
# MAGIC # Re-run of data transformation for delete indicators in ECARO by mistake

# COMMAND ----------

# # this code only runs if FULL_ROUND is set to True at the beginning of notebook.

# api_code_addr_df = api_code_addr_df.loc[api_code_addr_df["Code"] == "DM_POP_TOT_AGE"]

# display(api_code_addr_df)

# list_msg_out = []

# geo_codes = ['KAZ', 'KGZ', 'TJK', 'TKM', 'UZB', 'ARM', 'AZE', 'CYP', 'GEO', 'TUR', 'BLR', 'BGR', 'CZE', 'HUN', 'POL', 'MDA', 'ROU', 'RUS', 'SVK', 'UKR', 'DNK', 'EST', 'FIN', 'ISL', 'IRL', 'LVA', 'LTU', 'NOR', 'SWE', 'GBR', 'ALB', 'AND', 'BIH', 'HRV', 'GRC', 'VAT', 'ITA', 'XKX', 'MLT', 'MNE', 'MKD', 'PRT', 'SMR', 'SRB', 'SVN', 'ESP', 'AUT', 'BEL', 'FRA', 'DEU', 'LIE', 'LUX', 'MCO', 'NLD', 'CHE']

# dbfs_folder = dbfs_folder.replace("LACRO", "ECARO")

# dataflow_out = "ECARO" + ":" + "TRANSMONEE" + "(1.0)"

# # the destination format (similar to a SDMX Data Structure Definition)
# dsd_destination = {
#     "TMEE": [
#         {"id": "Dataflow", "type": "string"},
#         {"id": "REF_AREA", "type": "enum", "role": "dim"},
#         {"id": "INDICATOR", "type": "string", "role": "dim"},
#         {"id": "SEX", "type": "string", "role": "dim"},
#         {"id": "AGE", "type": "string", "role": "dim"},
#         {"id": "RESIDENCE", "type": "string", "role": "dim"},
#         {"id": "WEALTH_QUINTILE", "type": "string", "role": "dim"},
#         {"id": "TIME_PERIOD", "type": "string", "role": "time"},
#         {"id": "OBS_VALUE", "type": "string"},
#         {"id": "COVERAGE_TIME", "type": "string"},
#         {"id": "UNIT_MEASURE", "type": "string"},
#         {"id": "OBS_FOOTNOTE", "type": "string"},
#         {"id": "FREQ", "type": "string"},
#         {"id": "DATA_SOURCE", "type": "string"},
#         {"id": "UNIT_MULTIPLIER", "type": "string"},
#         {"id": "OBS_STATUS", "type": "string"},
#     ]
# }

# # TMEE DSD (data structure definition)
# dest_dsd = Destination("TMEE", dataflow_out)

# if FULL_ROUND:
#     # modify data dictionary for short run
#     # api_code_addr_df_query = api_code_addr_df.query(
#     #     "Data_Source.str.contains('LIMIT')"
#     # )

#     # actual loop (EXTRACT AND TRANSFORM)
#     # for index, row in api_code_addr_df_query.iterrows():
#     for index, row in api_code_addr_df.iterrows():
        
#         # Preprocess row data from data dictionary
#         data = preprocess_indicator_data(row)

#         indicator_code = data["indicator_code"]

#         print(indicator_code)
#         print(data["url_endpoint"])

#         # get source_key from indicator_source
#         source_key = data["source_key"]
#         # print(" - ".join([indicator_code, source_key, data['ext_type']]))
#         # print(data["url_endpoint"], ind_name, indicator_code)
#         # print(Dataflow(source_format).cod_map)
#         # print()
#         # type of extraction response (json, sdmx, etc) from data dictionary
#         source_format = data["source_format"]
        
#         # eventually write into file --> allows reading from SharePoint!
#         list_msg_out.append(f"Dealing with indicator: {indicator_code}")
#         # hack (two sources same indicator) --> rename data_raw filename `ind_name`
#         ind_name = (
#             indicator_code + "2"
#             if (source_format == "hlth_cd_acdr") | (data["numerator"] == "DM_CHLD_YOUNG_POP")
#             else indicator_code
#         )     

#         # TRANSFORMATION STEPS        
        
#         # build dataframe with indicator raw data
#         try:
#             print("Loading raw data...")
#             dbfs_raw_filepath = os.path.join(dbfs_folder, raw_path, ind_name + ".csv")
#             data_raw = pd.read_csv(dbfs_raw_filepath, dtype=str)
#             # if file_ext == ".csv":
#             #     data_raw = pd.read_csv(dbfs_raw_filepath, sepep = sep, dtype=str)
#             # elif file_ext == ".xlsx":
#             #     data_raw = pd.read_excel(dbfs_raw_filepath, dtype=str)
#         except pd.errors.ParserError as e:
#             print(f"⚠️ ParserError occurred for indicator: {indicator_code}")
#             list_msg_out.append("ERROR: ParserError")
#             list_msg_out.append(f"URL: {dbfs_raw_filepath}")
#             list_msg_out.append(f"DETAILS: {str(e)}")
#             continue

#         # retain only codes from csv headers
#         data_raw = rename_columns(data_raw)

#         print("data_raw")
#         display(data_raw)
        
#         # Check if 'CCRI' is the source and apply transformation
#         if "ccri" in indicator_code.lower():
#             data_raw = transform_ccri_data(data_raw)

#         # Determine the appropriate dataflow key based on the source format.
#         dataflow_key = get_dataflow_key(data_raw, source_format)

#         list_msg_out.append(f"Transform indicator: {indicator_code}, from dataflow: {dataflow_key}")

#         # "metadata" from data dictionary: constants at an indicator level
#         # they are only used if the column doesn't exist in raw data
#         # if empty, constants are added at a dataflow level
#         constants = {
#             "INDICATOR": indicator_code,
#             "UNIT_MEASURE": data["indicator_units"],
#             "OBS_FOOTNOTE": data["indicator_notes"],
#             "FREQ": data["indicator_freq"],
#             "OBS_STATUS": data["indicator_nature"],
#             "UNIT_MULTIPLIER": data["indicator_u_mult"],
#         }

#         # Apply standardized transformations, mapping, and validation 
#         data_trans = transform_batch(dataflow_key, data_raw, constants)

#         if data['ext_type'].lower() != "calculation":
#             data_trans = update_data_source(data_trans, source_key, dataflow_key)    

#         # save data to DBFS and/or SharePoint
#         if config["pipeline"]["sharepoint"]:
#             save_data_to_sharepoint(data_trans, "transformed", ind_name)
#         else:
#             save_data_to_dbfs(data_trans, "transformed", ind_name)

#         print()

# COMMAND ----------

# MAGIC %md
# MAGIC ---

# COMMAND ----------

# MAGIC %md
# MAGIC # Modification to extract_country_lists(input_str) function to correctly parse list enclosed in square brackets
# MAGIC
# MAGIC Taken from 'Calculation' worksheet of data dictiona

# COMMAND ----------

import re

def extract_country_lists(input_str):
    parts = input_str.split("], [")
    l = []
    for part in parts:
        # l.append([x.strip() for x in part.replace("[","").split(",")])
        l.append([x.strip() for x in re.sub(r"\[|\]", "", part).split(",")])
    return l
  

str_list_DM_COMP_POP = "[[], [], [AIA, ARG, ATG, BLZ, BOL, BRA, BRB, CHL, COL, CRI, CUB, DMA, DOM, ECU, GRD, GTM, GUY, HND, HTI, JAM, KNA, LCA, MEX, MSR, NIC, PAN, PER, PRY, SLV, SUR, TCA, TTO, URY, VCT, VEN, VGB], [AIA, ARG, ATG, BLZ, BOL, BRA, BRB, CHL, COL, CRI, CUB, DMA, DOM, ECU, GRD, GTM, GUY, HND, HTI, JAM, KNA, LCA, MEX, MSR, NIC, PAN, PER, PRY, SLV, SUR, TCA, TTO, URY, VCT, VEN, VGB]]"

str_list_DM_BRTS_COMP = "[[], [AIA, ARG, ATG, BLZ, BOL, BRA, BRB, CHL, COL, CRI, CUB, DMA, DOM, ECU, GRD, GTM, GUY, HND, HTI, JAM, KNA, LCA, MEX, MSR, NIC, PAN, PER, PRY, SLV, SUR, TCA, TTO, URY, VCT, VEN, VGB]]"

stripped_str_list = extract_country_lists(str_list_DM_BRTS_COMP)

print(stripped_str_list[0])
print(stripped_str_list[1][-1])
# print(stripped_str_list[2])
# print(stripped_str_list[3])

# COMMAND ----------

# MAGIC %md
# MAGIC # Test for wrong processing of `code:description` in `define_maps` notebook

# COMMAND ----------

# MAGIC %md
# MAGIC Opening the file raising an error for HVA_PMTCT_ARV_CVG (taken from https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNICEF,HIV_AIDS,1.0/
# MAGIC ) and all other files from HVA (taken from a different dataflow,	https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/HIV_AIDS/) to see if how the information is formatted in DATA_SOURCE column is different.
# MAGIC
# MAGIC If not, I can safely change to "code:description": True for the dataflow in define_maps notebook.
# MAGIC

# COMMAND ----------

df_issue_ind = pd.read_csv(os.path.join(dbfs_folder, raw_path, "HVA_PMTCT_ARV_CVG.csv"))

all_HVA_files = [os.path.join(dbfs_folder, raw_path, fn) for fn in os.listdir(os.path.join(dbfs_folder, raw_path)) if fn.startswith("HVA")]

list_dfs = [pd.read_csv(fp) for fp in all_HVA_files]

df_other = pd.concat(list_dfs, ignore_index=True)

# COMMAND ----------

print(df_issue_ind["DATA_SOURCE:Data Source"].unique())
print(df_other["DATA_SOURCE:Data Source"].unique())



# COMMAND ----------

print(df_other["SEX:Sex"].unique())

# COMMAND ----------

# MAGIC %md
# MAGIC ---

# COMMAND ----------

# MAGIC %md
# MAGIC # Missing data source

# COMMAND ----------

url = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNICEF_LACRO,LACRO_DATA_PORTAL_TEST,1.0/.....?format=sdmx-csv"

df_idw = pd.read_csv(url, dtype=str)

# COMMAND ----------

display(df_idw["DATA_SOURCE:Data Source"].value_counts().reset_index())

# COMMAND ----------

# Check for NaN (pandas nulls)
print(df_idw["DATA_SOURCE:Data Source"].isnull().sum())
print(df_idw["DATA_SOURCE:Data Source"].isna().sum())

# Check for empty strings
print((df_idw["DATA_SOURCE:Data Source"] == "").sum())

# Check for strings with only whitespace
print(df_idw["DATA_SOURCE:Data Source"].str.strip().eq("").sum())

df_idw.loc[df_idw["DATA_SOURCE:Data Source"].str.len() < 30]["DATA_SOURCE:Data Source"].value_counts()

# COMMAND ----------

display(df_idw.loc[df_idw["DATA_SOURCE:Data Source"].str.contains("extracted from")]["DATA_SOURCE:Data Source"].value_counts().reset_index())

# COMMAND ----------

# Check for NaN (pandas nulls)
print(df_idw["UNIT_MEASURE:Unit of measure"].isnull().sum())
print(df_idw["UNIT_MEASURE:Unit of measure"].isna().sum())

# Check for empty strings
print((df_idw["UNIT_MEASURE:Unit of measure"] == "").sum())

# Check for strings with only whitespace
print(df_idw["UNIT_MEASURE:Unit of measure"].str.strip().eq("").sum())

# df_idw.loc[df_idw["UNIT_MEASURE:Unit of measure"].str.len() < 30]["UNIT_MEASURE:Unit of measure"].value_counts()

# COMMAND ----------

df_idw["UNIT_MEASURE:Unit of measure"].value_counts()

# COMMAND ----------

df_out = pd.read_csv(os.)

# COMMAND ----------

# Check for NaN (pandas nulls)
print(df_out["DATA_SOURCE"].isnull().sum())
print(df_out["DATA_SOURCE"].isna().sum())

# Check for empty strings
print((df_out["DATA_SOURCE"] == "").sum())

# Check for strings with only whitespace
print(df_out["DATA_SOURCE"].str.strip().eq("").sum())

# COMMAND ----------

# MAGIC %md
# MAGIC ---

# COMMAND ----------

# MAGIC %md
# MAGIC # Get data from IDW to check there are no indicators that should not be there

# COMMAND ----------

no_ind = ["CR_INFORM", "HVA_EPI_DTH_ANN_0-19", "HVA_EPI_DTH_RT_0-14", "HVA_EPI_DTH_RT_15-19",  "HVA_EPI_INF_ANN_0-19", "HVA_EPI_INF_RT_0-14", "HVA_EPI_LHIV_0-19", "PT_ADLT_PS_NEC"]

for ind_code in no_ind:
  if df_idw["INDICATOR:Indicator"].str.startswith(ind_code).sum() > 0:
    print(ind_code)

# COMMAND ----------

df["INDICATOR:Indicator"].str.contains("INFORM").sum()

# COMMAND ----------

# MAGIC %md
# MAGIC ---

# COMMAND ----------

# MAGIC %md
# MAGIC # Edu indicators from BDDS UIS_ESTIMATES have data for LAC countries

# COMMAND ----------

df_uis_sdg = pd.read_csv(os.path.join(dbfs_folder, "data_in/bdds_data/SDG", "SDG_DATA_NATIONAL.csv"), dtype=str, sep=",")

# COMMAND ----------

df_uis_sdg

# COMMAND ----------

list_uis_codes = ["MATH_G2", "MATH_G2_F", "MATH_G2_M", "MATH_G2_URBAN", "MATH_G2_RURAL", "MATH_G3", "MATH_G3_F", "MATH_G3_M", "MATH_G3_URBAN", "MATH_G3_RURAL", "READ_G2", "READ_G2_F", "READ_G2_M", "READ_G2_URBAN", "READ_G2_RURAL", "READ_G3", "READ_G3_F", "READ_G3_M", "READ_G3_URBAN", "READ_G3_RURAL"]

for code in list_uis_codes:
  code_orig = code.replace("_", ".")
  df_filtered = df_uis_sdg.loc[(df_uis_sdg["INDICATOR_ID"] == code_orig) & df_uis_sdg["COUNTRY_ID"].isin(country_codes_3)]
  print(code)
  print(len(df_filtered))
  print()

# COMMAND ----------

# MAGIC %md
# MAGIC ---

# COMMAND ----------

# MAGIC %md
# MAGIC # Foundational Learning skills indicators from IDW are the same as in LACRO dataflow from UNESCO UIS reported in SDG database

# COMMAND ----------

df_ros_countries = pd.read_csv("aux_files/world_country_codes_RO.csv", dtype=str, sep=";")
df_lacro_countries = df_ros_countries.loc[df_ros_countries["Region Code"] == "LACRO"]
display(df_lacro_countries)
print(len(df_lacro_countries))

# COMMAND ----------

country_codes_iso3 = "+".join(df_lacro_countries["ISO 3-Code"].values.tolist())

url_idw_edu = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNICEF,EDUCATION_UIS_SDG,1.0/{country_codes}.ED_MAT_G23+ED_MAT_L1+ED_MAT_L2+ED_READ_G23+ED_READ_L1+ED_READ_L2....?format=csv".format(country_codes = country_codes_iso3)

df_idw_edu = pd.read_csv(url_idw_edu, dtype=str, sep=",")

# COMMAND ----------


display(df_idw_edu[["INDICATOR", "Indicator"]].drop_duplicates())

# COMMAND ----------

edu_ind_list_uis_to_check = ["ED_MAT_L1", "ED_MAT_L2", "ED_READ_L1", "ED_READ_L2"]

df_idw_edu_check = df_idw_edu.loc[df_idw_edu["INDICATOR"].isin(edu_ind_list_uis_to_check)]

display(df_idw_edu_check)
df_idw_edu_check["TIME_PERIOD"].value_counts().sort_index().plot(kind='bar')

print(df_idw_edu_check["INDICATOR_UIS"].str.contains("WPIA").sum())

# COMMAND ----------

# MAGIC %md
# MAGIC The primary education indicators "EDU_SDG_STU_L1_GLAST_REA" and "EDU_SDG_STU_L1_GLAST_MAT" corresponding to "READ.PRIMARY" and "MATH.PRIMARY" in SDG file of UNESCO have not been replaced by any other in the data dictionary, why?  
# MAGIC Is it because they are no longer published or because I made a mistake?

# COMMAND ----------

df_uis_sdg = pd.read_csv(os.path.join(dbfs_folder, "data_in/bdds_data/SDG", "SDG_DATA_NATIONAL.csv"), dtype=str, sep=",")

# COMMAND ----------

# MAGIC %md
# MAGIC ## Check that the PRIMARY indicators are the same in Education dataflow of IDW and from UNESCO

# COMMAND ----------


df_uis_sdg_primary_check = df_uis_sdg.loc[df_uis_sdg["INDICATOR_ID"].str.startswith(("READ.PRIMARY", "MATH.PRIMARY")) & df_uis_sdg["INDICATOR_ID"].str.endswith(("PRIMARY", ".F", ".M", ".RURAL", ".URBAN")) & df_uis_sdg["COUNTRY_ID"].isin(df_lacro_countries["ISO 3-Code"])]
print(len(df_uis_sdg_check))

df_idw_edu_primary_check = df_idw_edu_check.loc[df_idw_edu_check["INDICATOR_UIS"].str.contains("PRIMARY")]

# COMMAND ----------

# MAGIC %md
# MAGIC Check that the primary indicators are the same in Education dataflow of IDW and from UNESCO

# COMMAND ----------

df_uis_sdg_primary_check["INDICATOR_ID_as_idw"] = df_uis_sdg_primary_check["INDICATOR_ID"].str.replace(".","_")

# display(df_idw_edu_check["INDICATOR_UIS"].unique())
display(df_uis_sdg_primary_check["INDICATOR_ID_as_idw"].unique())

df_joined_edu_primary_check = pd.merge(df_idw_edu_primary_check, df_uis_sdg_primary_check, 
                               left_on = ["REF_AREA", "TIME_PERIOD", "INDICATOR_UIS"], 
                               right_on = ["COUNTRY_ID", "YEAR", "INDICATOR_ID_as_idw"], 
                               how = "outer")

df_joined_edu_primary_check

# COMMAND ----------

print(df_joined_edu_check["INDICATOR"].isnull().sum())
print(df_joined_edu_check["INDICATOR_ID"].isnull().sum())
print((df_joined_edu_check["INDICATOR"].notnull() & df_joined_edu_check["INDICATOR_ID"].notnull()).sum())

# COMMAND ----------

df_joined_edu_check.loc[df_joined_edu_check["INDICATOR_ID"].isnull()]

df_joined_edu_check.loc[(df_joined_edu_check["REF_AREA"] == "ARG") & (df_joined_edu_check["INDICATOR"] == "ED_MAT_L2") & (df_joined_edu_check["TIME_PERIOD"] == "2020")]

# COMMAND ----------

# MAGIC %md
# MAGIC **The rural and urban disaggregation seems not to be in Education dataflow in IDW**

# COMMAND ----------

df_joined_edu_check.loc[df_joined_edu_check["INDICATOR_ID"].str.endswith("URBAN", "RURAL")]

# COMMAND ----------

# MAGIC %md
# MAGIC ## Check that the SECONDARY indicators are the same in Education dataflow of IDW and from UNESCO

# COMMAND ----------

# MAGIC %md
# MAGIC **Continue from HERE**

# COMMAND ----------



url_lac_edu = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNICEF_LACRO,LACRO_DATA_PORTAL_TEST,1.0/{country_codes}.ED_MAT_G23+ED_MAT_L1+ED_MAT_L2+ED_READ_G23+ED_READ_L1+ED_READ_L2....?format=sdmx-csv".format(country_codes = country_codes_iso3)

list_edu_indicators_lac = ["EDU_SDG_STU_L2_GLAST_REA", "EDU_SDG_STU_L2_GLAST_MAT", ]
EDU_SDG_STU_L1_G2_MAT


df_lac_edu = pd.read_csv(url_lac_edu, sep=",")

# COMMAND ----------

# MAGIC %md
# MAGIC ## Grade 2 or 3 indicators

# COMMAND ----------

df_uis_sdg["INDICATOR_ID"].str.contains("G3").sum()

# COMMAND ----------

# MAGIC %md
# MAGIC ---

# COMMAND ----------

# MAGIC %md
# MAGIC # MNCH_SAB indicator in LACRO is wrong wrt the IDW

# COMMAND ----------

url_mnch = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNICEF,MNCH,1.0/HND.MNCH_SAB....?format=csv"

url_lacro_dp = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNICEF_LACRO,LACRO_DATA_PORTAL_TEST,1.0/HND.MNCH_SAB....?format=csv"

df_orig = pd.read_csv(url_mnch, dtype=str, sep=",")
df_lacro = pd.read_csv(url_lacro_dp, dtype=str, sep=",")

print(df_orig.columns)
print(df_lacro.columns)

print(len(df_orig))
print(len(df_lacro))

sel_cols = ["REF_AREA", "INDICATOR", "SEX", "AGE", "WEALTH_QUINTILE", "RESIDENCE", "TIME_PERIOD", "OBS_VALUE", "OBS_STATUS", "OBS_FOOTNOTE"]

df_merged = pd.merge(df_orig, df_lacro, on = sel_cols)

# (df_merged["DATA_SOURCE_x"] != df_merged["DATA_SOURCE_y"]).sum()

display(df_merged[["Data Source", "DATA_SOURCE_y"]])

# COMMAND ----------

# MAGIC %md
# MAGIC ---

# COMMAND ----------

# MAGIC %md
# MAGIC # UNICEF SDG indicators in data dictionary

# COMMAND ----------

# MAGIC %md
# MAGIC Browse manually https://sdmx.data.unicef.org/webservice/data.html and under "Dataflow" menu search for SDG. The dataflow codes are reported in the list below.

# COMMAND ----------

list_sdg_dataflow_ids = ["CHILD_RELATED_SDG", "SDG_CONSULT_2020_1", "SDG_CONSULT_2021", "SDG_CONSULT_2022", "SDG_CONSULT_2023", "SDG_CONSULT_2024", "SDG_PROG_ASSESSMENT", "SDG_PROG_ASSESSMENT_TEST"]

l = []

for code in list_sdg_dataflow_ids:
  url_sdg = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNICEF,{0},1.0/all?format=csv".format(code)
  if "CONSULT" in code:
    url_sdg = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNICEF_DRAFT,{0},1.0/all?format=csv".format(code)
  elif code == "SDG_PROG_ASSESSMENT_TEST":
    url_sdg = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNICEF_TEST,{0},1.0/all?format=csv".format(code)

  df_sdg = pd.read_csv(url_sdg, dtype=str, sep=",")

  l.extend(df_sdg["Indicator"].unique().tolist())
  
df_sdg_indicators = pd.DataFrame(l, columns = ["UNICEF SDG indicator"]).drop_duplicates()
print(len(l))
display(df_sdg_indicators)

# COMMAND ----------

# MAGIC %md
# MAGIC ---

# COMMAND ----------

# MAGIC %md
# MAGIC # Data dictionary: indicators in "Indicator" worksheet and flagged with "Y" in 'filter' column are all in "Snapshot" worksheet

# COMMAND ----------

df_dd = pd.read_excel(os.path.join(dbfs_folder, "data_in", "data_dictionary", "indicator_dictionary_LACRO.xlsx"), sheet_name=None)

df_ind = df_dd["Indicator"]
df_snp = df_dd["Snapshot"]

df_ind_filtered = df_ind.loc[df_ind["filter"] == "Y"]

df_ind_filtered.loc[~ df_ind_filtered["Code"].isin(df_snp["Code"])]

# COMMAND ----------

# MAGIC %md
# MAGIC ---

# COMMAND ----------

# MAGIC %md 
# MAGIC # Get indicator name as displayed online from WHO Global Health Observatory API

# COMMAND ----------

url_gho_data_api = "https://ghoapi.azureedge.net/api/{ind_code}"

url_gho_metadata_api = "https://ghoapi.azureedge.net/api/Indicator/{ind_code}"

# ind_code = "MORTADO"
# ind_code = "CHILDMORT10TO19"
ind_code = "ROTAC"

r = requests.get(url_gho_data_api.format(ind_code = ind_code))
print(r.json()["value"][0])
print(r.json()["value"][1000])

r = requests.get(url_gho_metadata_api.format(ind_code = ind_code))
# print(r.json())
print(r.text)



# COMMAND ----------

# r = requests.get("https://ghoapi.azureedge.net/api/Indicator?$filter=IndicatorName.contain eq 'Adolescent mortality rate (per 1 000 age specific cohort)'")

r = requests.get("https://ghoapi.azureedge.net/api/Indicator?$filter=contains(IndicatorName,'Rotavirus vaccines completed dose')")
print(r.json())

# COMMAND ----------

# MAGIC %md
# MAGIC Retrieve list of all indicator codes and names

# COMMAND ----------

url_gho_metadata_all = "https://ghoapi.azureedge.net/api/Indicator"

r = requests.get(url_gho_metadata_all)

df_ind_gho = pd.DataFrame(r.json()["value"])
display(df_ind_gho)

# COMMAND ----------

# MAGIC %md
# MAGIC ---

# COMMAND ----------

# MAGIC %md
# MAGIC # Get DATA_SOURCE of indicators
# MAGIC Based on indicators list of 'Combined' worksheet in data dictionary marked as Y in "Selected" column (the same are marked with "Y" in 'filter' column of 'Indicator' worksheet, is duplicated because 'Combined' worksheet bring information from different worksheets together in a single place and displays only essential and helpful one for a user).

# COMMAND ----------

df_out = pd.read_csv(os.path.join(dbfs_folder, trans_path, config["filenames"]["etl_out"] + ".csv"), dtype=str)

df_out_groupby_ind_data_source = df_out.groupby("INDICATOR")["DATA_SOURCE"].unique().reset_index()

df_out_groupby_ind_data_source["DATA_SOURCE_unique"] = df_out_groupby_ind_data_source.apply(lambda x: "\n•".join(list(x["DATA_SOURCE"])), axis=1)

# COMMAND ----------

df_dd_combined = pd.read_excel(os.path.join(dbfs_folder, "data_in", "data_dictionary", "indicator_dictionary_LACRO.xlsx"), sheet_name="Combined")


df_merged = pd.merge(df_dd_combined, df_out_groupby_ind_data_source[["INDICATOR", "DATA_SOURCE_unique"]], left_on="Code", right_on="INDICATOR", how="left")
df_merged.to_excel(os.path.join("aux_files", "indicator_data_source.xlsx"))

# COMMAND ----------

# df_merged[]

indx_filter = df_merged["INDICATOR"].notnull()
print(indx_filter.sum())

(df_merged.loc[indx_filter]["INDICATOR"] == df_dd_combined.loc[indx_filter]["Code"]).sum()



# COMMAND ----------

# MAGIC %md
# MAGIC # Number of selected indicators and selected SDG indicators

# COMMAND ----------

df_dd_ind = pd.read_excel(os.path.join("/home/andre/code/lacro-data-portal-etl/", "data_in", "data_dictionary", "indicator_dictionary_LACRO.xlsx"), sheet_name="Indicator")

df_all_count = df_dd_ind.loc[df_dd_ind["filter"] == "Y"].groupby("Domain").size().reset_index(name="Number of indicators")

df_sdg_count = df_dd_ind.loc[(df_dd_ind["filter"] == "Y") & df_dd_ind["Name"].str.contains("SDG")].groupby("Domain").size().reset_index(name="Number of SDG indicators")

df_merged_count = pd.merge(df_all_count, df_sdg_count, on="Domain").rename(columns={"Domain":"Domain from reference"}).sort_values("Number of indicators", ascending=False).reset_index(drop=True)

totals = df_merged_count[["Number of indicators", "Number of SDG indicators"]].sum()
totals["Domain from reference"] = "Total"
totals_row = pd.DataFrame([totals])

df_merged_count_sum = pd.concat([df_merged_count, totals_row], ignore_index=True)

# df_merged_count_sum = df_merged_count_sum.set_index("Domain from reference")

# df_merged_count_sum

def bold_total(s):
    # s is the column Series
    return ['font-weight: bold' if v == 'Total' else '' for v in s]

# Styling function to bold the entire row if 'Domain from reference' is 'Total'
def bold_total_row(row):
    if row["Domain from reference"] == "Total":
        return ['font-weight: bold'] * len(row)  # bold for all columns
    return [''] * len(row)  # no style for other rows

# Apply styling to the "Domain from reference" column
# styled = df_merged_count_sum.style.apply(bold_total_row, axis=1)


styled = (
    df_merged_count_sum.style
      .apply(bold_total_row, axis=1)  # bold Total row
      .set_properties(subset=["Domain from reference"], **{"text-align": "left"})  # left align column
#       .set_table_styles([  # optional: pandas-like table style
#           {"selector": "thead", "props": [("background-color", "#f0f0f0"), ("font-weight", "bold")]},
#           {"selector": "td", "props": [("padding", "6px"), ("border", "1px solid #d0d0d0")]},
#           {"selector": "th", "props": [("padding", "6px"), ("border", "1px solid #d0d0d0")]}
#       ])
      .hide_index()  # optional
)

styled

# COMMAND ----------

# MAGIC %md
# MAGIC ---

# COMMAND ----------

# MAGIC %md
# MAGIC # Revised domains and sub-domains only for selected indicators

# COMMAND ----------

df_dd_ind = pd.read_excel(os.path.join(dbfs_folder, "data_in", "data_dictionary", "indicator_dictionary_LACRO.xlsx"), sheet_name="Indicator")

df_dd_ind = df_dd_ind.loc[df_dd_ind["filter"] == "Y"]

df_dd_ind_groupby_domain_subdomain = df_dd_ind.groupby("Domain")["Sub-Domain"].unique().reset_index()

# df_dd_ind_groupby_domain_subdomain["Sub-Domain_unique"] = df_dd_ind_groupby_domain_subdomain.apply(lambda x: "\n•".join(list(x["Sub-Domain"]) if not pd.isna(x["Sub-Domain"]) else None), axis=1)

display(df_dd_ind_groupby_domain_subdomain)

# COMMAND ----------

# MAGIC %md
# MAGIC The below code to be run locally in order to show a nicely displayed table.  
# MAGIC   
# MAGIC The "Number of SDG indicators" is trying to *not* count multiple types the SDG indicators for each domain. For example if we have different series corresponding to the same SDG indicator number (e.g. SDG 16.2.2) or if we have different indicators, one per each age group or education level, which are taking data from the same SDG series but splitting across multiple indicators (one per each age group or education level).

# COMMAND ----------

df_dd_ind = pd.read_excel(os.path.join("/home/andre/code/lacro-data-portal-etl/", "data_in", "data_dictionary", "indicator_dictionary_LACRO.xlsx"), sheet_name="Indicator")

df_dd_ind["Domain"] = df_dd_ind["Domain"].str.strip()

df_dd_ind["SDG_number"] = df_dd_ind["Name"].apply(lambda x : x.split("SDG ")[1] if "SDG" in x else None)

df_all_count = df_dd_ind.loc[df_dd_ind["filter"] == "Y"].groupby("Domain").size().reset_index(name="Number of indicators")

# df_sdg_count = df_dd_ind.loc[(df_dd_ind["filter"] == "Y") & df_dd_ind["Name"].str.contains("SDG")].groupby("Domain").size().reset_index(name="Number of SDG indicators")

df_sdg_count_unique_SDG = df_dd_ind.loc[(df_dd_ind["filter"] == "Y") & df_dd_ind["Name"].str.contains("SDG")].groupby("Domain").agg({"SDG_number":"nunique"}).reset_index().rename(columns={"SDG_number":"Number of SDG indicators"})

# display(df_sdg_count_unique_SDG)

# df_merged_count = pd.merge(df_all_count, df_sdg_count, on="Domain").sort_values("Number of indicators", ascending=False).reset_index(drop=True)
df_merged_count = pd.merge(df_all_count, df_sdg_count_unique_SDG, on="Domain").reset_index(drop=True)


totals = df_merged_count[["Number of indicators", "Number of SDG indicators"]].sum()
totals["Domain"] = "Total"
totals_row = pd.DataFrame([totals])

df_merged_count_sum = pd.concat([df_merged_count, totals_row], ignore_index=True)

# Add +5 to Adolescent health
# display(df_merged_count_sum.loc[df_merged_count_sum["Domain"] == "Adolescent health"])
df_merged_count_sum.loc[df_merged_count_sum["Domain"] == "Adolescent health", ["Number of indicators"]] = 7
df_merged_count_sum.loc[df_merged_count_sum["Domain"] == "Adolescent health", ["Number of SDG indicators"]] = 4


def bold_total(s):
    # s is the column Series
    return ['font-weight: bold' if v == 'Total' else '' for v in s]

# Styling function to bold the entire row if 'Domain from reference' is 'Total'
def bold_total_row(row):
    if row["Domain"] == "Total":
        return ['font-weight: bold'] * len(row)  # bold for all columns
    return [''] * len(row)  # no style for other rows

# Apply styling to the "Domain from reference" column
# styled = df_merged_count_sum.style.apply(bold_total_row, axis=1)

# Column we want to left-align
col_name = "Domain"

# Find its column index
col_idx = df_merged_count_sum.columns.get_loc(col_name)

# Build the CSS selector for that header
selector = f"th.col_heading.level0.col{col_idx}"


styled = (
    df_merged_count_sum.style
      .apply(bold_total_row, axis=1)  # bold Total row
      .set_properties(subset=[col_name], **{"text-align": "left !important"}) # left align column, the !important is crucial to enforce it!
      .set_properties(**{'font-size': '20pt', "padding": "4px 12px"}) # top/bottom, left/right
      .set_table_styles(
          [{"selector": selector, "props": [("text-align", "left !important")]}, {'selector': 'th', 'props': [('font-size', '20pt')]}],
          overwrite=False
      )
#       .set_table_styles([  # optional: pandas-like table style
#           {"selector": "thead", "props": [("background-color", "#f0f0f0"), ("font-weight", "bold")]},
#           {"selector": "td", "props": [("padding", "6px"), ("border", "1px solid #d0d0d0")]},
#           {"selector": "th", "props": [("padding", "6px"), ("border", "1px solid #d0d0d0")]}
#       ])
      .hide_index()  # optional
)

styled

# COMMAND ----------

# MAGIC %md
# MAGIC ---

# COMMAND ----------

# MAGIC %md
# MAGIC # Check indicator is the same in UNICEF IDW as in SDg database (the original source of the indicator in the data dictionary)

# COMMAND ----------

df_sdg = pd.read_excel(os.path.join(dbfs_folder, "data_in", "SH_FPL_MTMM.xlsx"), sheet_name="Record format")

df_sdg["TimePeriod"] = df_sdg["TimePeriod"].astype(str)

df_mapping_countries_m49_isoa3 = dict(zip(country_codes_df["M49 Code"], country_codes_df["ISO 3-Code"]))

df_sdg["iso_a3_code"] = df_sdg["GeoAreaCode"].map(df_mapping_countries_m49_isoa3)

df_sdg_lac = df_sdg.loc[df_sdg["iso_a3_code"].notnull()]

df_sdg_lac = df_sdg_lac.drop(columns=["Goal", "Target", "Indicator", "Sex", "Units", "Nature", "FootNote", "GeoInfoUrl", "Time_Detail", "TimeCoverage", "UpperBound", "LowerBound", "BasePeriod", "Reporting Type"])

df_sdg_lac["Age"] = df_sdg_lac["Age"].replace({"15-49":"Y15T49"})

# display(df_sdg_lac.loc[df_sdg_lac["iso_a3_code"] == "ARG"])

# COMMAND ----------

df_idw = pd.read_csv("https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNICEF,MNCH,1.0/.MNCH_DEMAND_FP.......?format=csv", dtype=str)

df_idw_lac = df_idw.loc[df_idw["REF_AREA"].isin(country_codes_df["ISO 3-Code"])]

# display(df_idw_lac.loc[df_idw_lac["REF_AREA"] == "ARG"])

uppercase_cols = [col for col in df_idw_lac.columns if (col.isupper() | (col == "Data Source"))]
df_idw_lac = df_idw_lac[uppercase_cols]

df_idw_lac = df_idw_lac.drop(columns=["SEX", "AGE_AT_BIRTH", "WEALTH_QUINTILE", "RESIDENCE", "MOTHER_EDUCATION", "UNIT_MULTIPLIER", "UNIT_MEASURE", "SERIES_FOOTNOTE", "SUB_SECTOR", "SOWC_FLAG_A", "DATA_SOURCE_PRIORITY", "OBS_STATUS", "OBS_CONF", "LOWER_BOUND", "UPPER_BOUND", "WGTD_SAMPL_SIZE", "UNWGTD_SAMPL_SIZE", "TIME_PERIOD_METHOD"])

df_idw_lac

# COMMAND ----------

df_merged = pd.merge(df_sdg_lac, df_idw_lac, left_on = ["iso_a3_code", "TimePeriod", "Age"], right_on = ["REF_AREA", "TIME_PERIOD", "AGE"], how="outer", indicator=True)

df_merged["_merge"] = df_merged["_merge"].replace({"left_only":"SDG_only", "right_only":"IDW_only"})

display(df_merged)

# COMMAND ----------

df_merged.loc[(df_merged["Age"] == "Y15T49") | (df_merged["AGE"] == "Y15T49")]["_merge"].value_counts()

# COMMAND ----------

df_merged_both = df_merged.loc[df_merged["_merge"] == "both"]

print((df_merged_both["Value"] != df_merged_both["OBS_VALUE"]).sum())
print((df_merged_both["Value"] == df_merged_both["OBS_VALUE"]).sum())

# COMMAND ----------

# MAGIC %md
# MAGIC # Test functions to read Nutrition data from JME dataset as reported by countries

# COMMAND ----------

# Define a function to determine 'INDICATOR' and 'UNIT_MEASURE' based on conditions
def determine_indicator_nutrition(row):
    indicator_mapping = {
      Wasting
        "Wasting" : ("NT_ANT_WHZ_NE2_COUNTRY", "PCNT"), 
        "Stunting" : ("NT_ANT_HAZ_NE2_COUNTRY", "PCNT"), 
        "Overweight" : ("NT_ANT_WHZ_PO2_COUNTRY", "PCNT"),
    }
    
    # Check direct mappings
    if row['Indicator'] in indicator_mapping:
        return pd.Series(indicator_mapping[row['Indicator']])
    
    return pd.Series(['', ''])  # Return empty values for non-matching rows

# COMMAND ----------

## Uncomment to create directory if does not exist
# os.makedirs(os.path.join(dbfs_folder, "data_in", "nutrition_country_data"))

df_tmp = pd.read_excel(os.path.join(dbfs_folder, "data_in", "nutrition_country_data", "jme_database_source_2025.xlsx"), sheet_name="Primary Data")
df_notes = pd.read_excel(os.path.join(dbfs_folder, "data_in", "nutrition_country_data", "jme_database_source_2025.xlsx"), sheet_name="Notes")
# Create a Series with the mapping of footnote to description
d = dict(zip(df_notes["Note"], df_notes["Description"]))
dict_notes = {k: v for k, v in d.items() if pd.notna(v)}


id_vars = ["ISO code", "Survey year", "Year*", "Stratifier", "Report Author", "Source", "Short Source"]

# Use .melt() to unpivot data separately for indicator names and footnotes
value_vars = ["Wasting", "Overweight", "Stunting"] 
footnote_vars = ["Wasting Footnote", "Overweight Footnote", "Stunting Footnote"]

df_values = pd.melt(df_tmp, id_vars = id_vars, value_vars = value_vars, var_name='indicator_name', value_name='indicator_value')

df_footnotes = pd.melt(df_tmp, id_vars = id_vars, value_vars = footnote_vars, var_name='footnote_name', value_name='footnote_abbr')
# Extract indicator name of footnote from 'footnote_abbr' and insert it as 'indicator_name' column to match with the same column in df_values
df_footnotes["indicator_name"] = df_footnotes["footnote_name"].str.split(" ").str[0]

# Replace footnotes abbreviations with note description
# IMPORTANT: each letter is a separate note but numbers are taken as a whole (not each digit separated)
# So we need to split letters individually, but numbers stay as a whole.
# 🔎 Explanation of the regex expression inside re.findall():
# [A-Za-z] → match a single letter
# | → OR
# \d+ → match a full sequence of digits (not split into single digits)
df_footnotes["footnote_value"] = df_footnotes["footnote_abbr"].apply(lambda x: " ".join([dict_notes[n] + "." for n in re.findall(r"[A-Za-z]|\d+", x)]) if not pd.isna(x) else "")

def insert_end_dot(s):
    if not s.endswith("."):
      return s + "."
    else:
      return s
  
def source_info(x):
    # Merge information in "Report Author", "Source" and "Short Source" into a single column. Append at end link to the data file.
    si = insert_end_dot(x["Source"]) + " " + "Report author(s): " + insert_end_dot(x["Report Author"]) + " " + "Data extracted from https://data.unicef.org/wp-content/uploads/2019/04/jme_database_source_2025.xlsx"
    if x["Short Source"] != "Other":
        si = x["Short Source"] + " - " + si
    return si


# Create new column with source information.
df_footnotes["source_all"] = df_footnotes.apply(lambda x: source_info(x), axis = 1)

# Merge unpivoted DataFrames with values and footnotes
df_nt = pd.merge(df_values, df_footnotes, left_on = id_vars + ["indicator_name"], right_on = id_vars + ["indicator_name"], how="outer")

# To confirm that the columns are merged properly use the number of entries in the dataframes.
print(len(df_values))
print(len(df_footnotes))
print(len(df_nt))

display(df_nt)

df_nt


# Apply the function to determine 'INDICATOR' and 'UNIT_MEASURE'
df_nt[['INDICATOR', 'UNIT_MEASURE']] = df_nt.apply(determine_indicator, axis=1)

# Filter the DataFrame to keep only rows where 'INDICATOR' is not blank
df_nt = df_nt[df_nt['INDICATOR'] != '']

# Filter the DataFrame to keep only indicator codes from the data dictionary
df_nt = df_nt.loc[df_nt["INDICATOR"].isin(sel_ind_codes)]

return df_nt


# COMMAND ----------

# MAGIC %md
# MAGIC ---

# COMMAND ----------

# MAGIC %md
# MAGIC # Check information contained in some columns like OBS_STATUS in other UNICEF dataflows

# COMMAND ----------


dataflows_list = ["CME", "DM" "EDUCATION", "MG", "WASH_HOUSEHOLDS", "WASH_SCHOOLS", "IMMUNISATION", "HIV_AIDS", "NUTRITION", "MNCH"] # "GLOBAL_DATAFLOW"

for dataflow_id in dataflows_list:
    url_dataflow = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNICEF,{dataflow_id},1.0/all?format=csv".format(dataflow_id = dataflow_id)
    df = pd.read_csv(url_dataflow, dtype=str)
    print(dataflow_id)
    # display(df["COVERAGE_TIME"].value_counts())
    display(df["OBS_STATUS"].value_counts())

# COMMAND ----------

df_nt = pd.read_csv("https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNICEF,{dataflow_id},1.0/all?format=csv".format(dataflow_id = "NUTRITION"), dtype=str)
df_nt[["OBS_STATUS", "Observation Status"]].drop_duplicates()

# COMMAND ----------

# MAGIC %md
# MAGIC ---

# COMMAND ----------

# MAGIC %md
# MAGIC # Issue with SD_MDP_CSMP in SDG API
# MAGIC
# MAGIC The source URL is constructed similarly to other indicators URLs, so checking if that code is yet existing

# COMMAND ----------

url_test = "https://unstats.un.org/sdgapi/v1/sdg/Indicator/List"

r = requests.get(url_test)

r_json = r.json()

r_json

sel_ind = "SD_MDP_CSMP"

for el in r_json:
    for k, v in el.items():
        if k == "series":
            # Inside list v there is one dictionary per series item
            for s in v:
                if s['code'] == sel_ind:
                    print(s)

# COMMAND ----------

# MAGIC %run ./extraction/data_extraction

# COMMAND ----------

# year range
year_ini = 1950
year_end = 2026

# parameters: API-SDMX request dataflow from UN-SDG
sdg_api_params = {"startPeriod": str(year_ini), "endPeriod": str(year_end)}
# parameters: API-SDMX request dataflow from Helix
helix_api_params = {**sdg_api_params, "locale": "en"}

# parameters: web scrape UN treaties
un_web_params = {
    "src": "TREATY",
    "clang": "_en",
}

# API headers (compress response)
compress_header = {"Accept-Encoding": "gzip"}
# API headers for SDMX type API sources (desired format)
sdmx_headers = {
    **compress_header,
    "Accept": "application/vnd.sdmx.data+csv;version=1.0.0",
}

# COMMAND ----------


###

list_msg_out = []

# This URL works because there is at least one country code (in M49) that exists
# url_data = "https://data.un.org/ws/rest/data/DF_SDG_GLH/..SD_MDP_CSMP.76+152+24..........."

# This URL DOES NOT WORK because there are ONLY COUNTRIES with no data and instead of an empty DataFrame it raises a server error
# url_data = "https://data.un.org/ws/rest/data/DF_SDG_GLH/..SD_MDP_CSMP.76+152..........."
url_data = "https://data.un.org/ws/rest/data/DF_SDG_GLH/..SD_MDP_CSMP............"

indicator_raw = safe_api_request(url_data, sdg_api_params, sdmx_headers)

if indicator_raw:
    # Get content disposition header
    content_disposition = indicator_raw.headers.get("Content-Disposition")

    # Prepare reader buffer
    buffer_read = BufferedReader(
        BytesIO(
            gzip.decompress(indicator_raw.content)
            if content_disposition and "gz" in content_disposition
            else indicator_raw.content
        )
    )

    df_ind = pd.read_csv(StringIO(buffer_read.read().decode("utf-8")))

    display(df_ind)

    print(df_ind["REF_AREA"].isin(country_codes_m49).sum())

else:
  print(list_msg_out)

# COMMAND ----------

# MAGIC %md
# MAGIC ---

# COMMAND ----------

# MAGIC %md
# MAGIC # Identify indicator code with gender _O or _U to be removed

# COMMAND ----------

df_out = pd.read_csv(os.path.join(dbfs_folder, trans_path, config["filenames"]["etl_out"] + ".csv"), dtype=str)

df_out.loc[~df_out["SEX"].isin(["_T", "F", "M"])]["INDICATOR"].unique()

# COMMAND ----------

# df_test = pd.read_csv(os.path.join(dbfs_folder, raw_path, "PT_VC_HTF_DETV" + ".csv"), dtype=str)

###

list_msg_out = []

# This URL works because there is at least one country code (in M49) that exists
# url_data = "https://data.un.org/ws/rest/data/DF_SDG_GLH/..SD_MDP_CSMP.76+152+24..........."

# This URL DOES NOT WORK because there are ONLY COUNTRIES with no data and instead of an empty DataFrame it raises a server error
# url_data = "https://data.un.org/ws/rest/data/DF_SDG_GLH/..SD_MDP_CSMP.76+152..........."
url_data = "https://data.un.org/ws/rest/data/DF_SDG_GLH/..VC_HTF_DETVFL............"

indicator_raw = safe_api_request(url_data, sdg_api_params, sdmx_headers)

if indicator_raw:
    # Get content disposition header
    content_disposition = indicator_raw.headers.get("Content-Disposition")

    # Prepare reader buffer
    buffer_read = BufferedReader(
        BytesIO(
            gzip.decompress(indicator_raw.content)
            if content_disposition and "gz" in content_disposition
            else indicator_raw.content
        )
    )

    df_ind = pd.read_csv(StringIO(buffer_read.read().decode("utf-8")))

    display(df_ind)

    display(df_ind["SEX"].value_counts())

else:
  print(list_msg_out)

# COMMAND ----------

# MAGIC %md
# MAGIC # Nutrition indicators from UNICEF IDW

# COMMAND ----------

# MAGIC %md
# MAGIC ## Check that SEX "_T" for each (country, year, source) is NOT outside the range given by "M" and "F".

# COMMAND ----------

url_nut = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNICEF,NUTRITION,1.0/{country_codes}.{ind_id}..Y0T4._T._T._T.?format=csv"

list_nut_indicators = ["NT_ANT_WHZ_PO2", # Overweight
                       "NT_ANT_HAZ_NE2", # Stunting
                       "NT_ANT_WHZ_NE2", # Wasting,
                       "NT_ANT_WAZ_NE2"] # Underweight

l_issues = []

cols_to_group = ["INDICATOR", "Indicator", "REF_AREA", "Geographic area", "TIME_PERIOD", "DATA_SOURCE"]
cols_var = ["SEX", "OBS_VALUE", "OBS_FOOTNOTE"]

for ind in list_nut_indicators:

  print(ind)
  url_nut_ind = url_nut.format(country_codes = "+".join(country_codes_3), ind_id = ind)
  df_ind = pd.read_csv(url_nut_ind)

  df_ind_filtered = df_ind.query("AGE == 'Y0T4' and WEALTH_QUINTILE == '_T' and RESIDENCE == '_T' and MATERNAL_EDU_LVL == '_T' and HEAD_OF_HOUSE == '_T'")
  
  df_grp = df_ind_filtered.groupby(by=cols_to_group)

  for i, grp in df_grp:
    if grp["SEX"].isin(["_T", "F", "M"]).sum() == 3:
      filtered_sex = grp.query("SEX == 'F' or SEX == 'M'")
      filtered_tot = grp.query("SEX == '_T'")
      if ((filtered_tot["OBS_VALUE"].values[0] > filtered_sex["OBS_VALUE"].max()) | (filtered_tot["OBS_VALUE"].values[0] < filtered_sex["OBS_VALUE"].min())):
        sel_gep = grp[cols_var]
        for el in sel_gep.values:
          l_issues.append([] + list(i) + list(el))
    elif ((len(grp) > 3) | (len(grp) in [0,2])):
      print("ERROR")

df_issues = pd.DataFrame(l_issues, columns = cols_to_group + cols_var).sort_values(by = ["INDICATOR", "REF_AREA", "TIME_PERIOD", "SEX"])
df_issues.to_csv(os.path.join(dbfs_folder, "data_out", "nutrition_indicators_issues_tot_vs_sex" + ".csv"), index=False)

# COMMAND ----------

# MAGIC %md
# MAGIC ## For every (indicator, country, year), there are points with `DATA_PRIORITY == 1`

# COMMAND ----------

url_nut = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNICEF,NUTRITION,1.0/{country_codes}.{ind_id}..Y0T4._T._T._T.?format=csv"

list_nut_indicators = ["NT_ANT_WHZ_PO2", # Overweight
                       "NT_ANT_HAZ_NE2", # Stunting
                       "NT_ANT_WHZ_NE2", # Wasting,
                       "NT_ANT_WAZ_NE2"] # Underweight

l_issues = []

cols_to_group = ["INDICATOR", "Indicator", "REF_AREA", "Geographic area", "TIME_PERIOD"]

for ind in list_nut_indicators:

  url_nut_ind = url_nut.format(country_codes = "+".join(country_codes_3), ind_id = ind)
  df_ind = pd.read_csv(url_nut_ind, dtype=str)

  ## TIME_PERIOD can be in the format 2018-06 instead of 2018 to avoid duplicates in year. This way I am creating the duplicates in year
  df_ind["TIME_PERIOD"] = df_ind["TIME_PERIOD"].str.split("-").str[0]

  df_ind_filtered = df_ind.query("AGE == 'Y0T4' and WEALTH_QUINTILE == '_T' and RESIDENCE == '_T' and MATERNAL_EDU_LVL == '_T' and HEAD_OF_HOUSE == '_T'")
  
  df_grp = df_ind_filtered.groupby(by=cols_to_group)

  # Must always have at least one "DATA_SOURCE_PRIORITY" == "1"
  for i, grp in df_grp:
    if (grp["DATA_SOURCE_PRIORITY"] == "1").sum() == 0:
      print("ERROR:")
      print(i)
      print(grp[["SEX", "OBS_VALUE", "OBS_FOOTNOTE", "DATA_SOURCE", "DATA_SOURCE_PRIORITY"]])
      print("="*30)

  print(ind)

  # "DATA_SOURCE_PRIORITY" for duplicates and not
  print("\nTOTAL")
  display(df_ind_filtered["DATA_SOURCE_PRIORITY"].value_counts())
  indx_dupl = df_ind_filtered.duplicated(subset = cols_to_group, keep = False)
  df_not_dupl = df_ind_filtered.loc[~indx_dupl]
  df_dupl = df_ind_filtered.loc[~indx_dupl]
  print("\nDATA_SOURCE_PRIORITY in NOT duplicates")
  display(df_not_dupl["DATA_SOURCE_PRIORITY"].value_counts())
  print("\nDATA_SOURCE_PRIORITY in duplicates")
  df_dupl_grp = df_dupl.groupby(by=cols_to_group)
  # display(df_dupl_grp["DATA_SOURCE_PRIORITY"].count())
  # display(df_dupl["DATA_SOURCE_PRIORITY"].value_counts())

  ## Look into duplicates
  cols_dupl = cols_to_group + ["SEX"] 
  sel_cols = cols_dupl + ["DATA_SOURCE"]
  show_cols = sel_cols + ["DATA_SOURCE_PRIORITY", "OBS_VALUE", "OBS_FOOTNOTE"]
  df_dupl = df_ind_filtered.loc[df_ind_filtered.duplicated(subset = cols_dupl, keep = False)].sort_values(by=sel_cols)
  display(df_dupl[show_cols])
# df_issues = pd.DataFrame(l_issues, columns = cols_dupl + cols_var).sort_values(by = ["INDICATOR", "REF_AREA", "TIME_PERIOD", "SEX"])
# df_issues.to_csv(os.path.join(dbfs_folder, "data_out", "nutrition_indicators_issues_tot_vs_sex" + ".csv"), index=False)

# COMMAND ----------

# MAGIC %md
# MAGIC ## Duplicated data from nutrition indicator 
# MAGIC This duplication popped up on 18 Nov despite earlier was not there in the original IDW nutrition dataflow. 
# MAGIC
# MAGIC The duplication is across all nutrition indicators specifically for Peru and 2015 year, where in this case the DATA_SOURCE_PRIORITY column when = 1 was not sufficient to select the duplicates.

# COMMAND ----------

indicator_codes = ["NT_ANT_WHZ_PO2", "NT_ANT_HAZ_NE2", "NT_ANT_WHZ_NE2", "NT_ANT_WAZ_NE2"]

raw_dim_cols = [
    "REF_AREA:Geographic area",
    "SEX:Sex",
    "AGE:Current age",
    "RESIDENCE:Residence",
    "WEALTH_QUINTILE:Wealth Quintile",
    "TIME_PERIOD:Time period",
]

trans_dim_cols = [
    "REF_AREA",
    "SEX",
    "AGE",
    "RESIDENCE",
    "WEALTH_QUINTILE",
    "TIME_PERIOD",
]

for indicator_code in indicator_codes:
  print(indicator_code)
  # df_ind_dupl = pd.read_csv(dbfs_folder + "/data_out/data_raw/{ic}.csv".format(ic=indicator_code), dtype=str)

  # df_ind_dupl["TIME_PERIOD:Time period"] = df_ind_dupl["TIME_PERIOD:Time period"].str.split("-").str[0]

  # indx_dupl = df_ind_dupl.duplicated(subset = raw_dim_cols, keep=False)

  # display(df_ind_dupl.loc[indx_dupl])

  # print(df_ind_dupl["INDICATOR:Indicator"].value_counts())
  # print(len(df_ind_dupl))
  
  

  # for col_filter, val_filter in config["special_indicators"]["ind_dict_filter"][indicator_code].items():
  #   print((df_ind_dupl[col_filter] == val_filter).sum())


  df_ind_trans_dupl = pd.read_csv(dbfs_folder + "/data_out/data_transformed/{ic}.csv".format(ic=indicator_code), dtype=str)
  indx_dupl_trans = df_ind_trans_dupl.duplicated(subset = trans_dim_cols, keep=False)
  if indx_dupl_trans.sum() > 0:
    display(df_ind_trans_dupl.loc[indx_dupl_trans])
  
  print('\n--------\n')

# COMMAND ----------

# MAGIC %md
# MAGIC ## Copy data from old file without duplicates into new file

# COMMAND ----------

df_nut_ind = pd.read_csv(dbfs_folder + "/data_out/data_transformed/{ic}_from_IDW.csv".format(ic="NT_ANT_WHZ_PO2"), dtype=str)

df_nut_ind = df_nut_ind.rename(columns = {"DATAFLOW": "Dataflow"})

df_nut_ind.columns = df_nut_ind.columns.str.split(":").str[0]

cols_vals_strip = ["Dataflow",	"REF_AREA", "INDICATOR", "SEX",	"AGE", "RESIDENCE", "WEALTH_QUINTILE", "FREQ", "UNIT_MULTIPLIER", "UNIT_MEASURE",	"OBS_STATUS"]

for col in cols_vals_strip:
  df_nut_ind[col] = df_nut_ind[col].str.split(":").str[0]

indx_dupl = df_nut_ind.duplicated(subset = trans_dim_cols, keep=False)
if indx_dupl.sum() > 0:
  print("DUPLICATES")
  display(df_nut_ind.loc[indx_dupl])  

df_nut_ind.to_csv(dbfs_folder + "/data_out/data_transformed/{ic}.csv".format(ic="NT_ANT_WHZ_PO2"), index=False)

# COMMAND ----------

# MAGIC %md
# MAGIC ---

# COMMAND ----------

# MAGIC %md
# MAGIC
# MAGIC # Data in dataflow check

# COMMAND ----------

url_data = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/UNICEF_LACRO,LACRO_DATA_PORTAL_TEST,1.0/all?format=csv&labels=both"

df_data = pd.read_csv(url_data, dtype=str)

df_ind = pd.read_excel(os.path.join(dbfs_folder, "data_in", "data_dictionary", "indicator_dictionary_LACRO.xlsx"), sheet_name="Indicator")
df_sel_ind = df_ind.loc[df_ind["filter"] == "Y"]

# COMMAND ----------

df_data.isnull().sum(axis=0)

# COMMAND ----------

# MAGIC %md
# MAGIC - Indicators in dataflow not in indicator list and viceversa

# COMMAND ----------

print((~df_data["INDICATOR"].isin(df_sel_ind["Code"])).sum())
print((~df_sel_ind["Code"].isin(df_data["INDICATOR"])).sum())

# COMMAND ----------

df_data.loc[df_data["Indicator"].isnull()]["INDICATOR"].isin(df_sel_ind["Code"]).sum()

# COMMAND ----------

# MAGIC %md
# MAGIC - REF_AREA = 19, 419?

# COMMAND ----------

df_data.loc[df_data["REF_AREA"].str.isnumeric()]

# COMMAND ----------

# MAGIC %md
# MAGIC - Geographic area = unexpected blanks

# COMMAND ----------

## Old example
# df_data[df_data["Geographic area"].isnull()]["REF_AREA"].value_counts()

# COMMAND ----------

df_data[df_data["Geographic area"].isnull()]["REF_AREA"].value_counts()

# COMMAND ----------

# MAGIC
# MAGIC %md
# MAGIC - Indicator - unexpected blanks

# COMMAND ----------

print((df_data["INDICATOR"].isnull()).sum())
print((df_data["Indicator"] == "").sum())
print(df_data[df_data["Indicator"].isnull()]["INDICATOR"].isin(df_sel_ind["Code"]).sum())

# COMMAND ----------

# MAGIC %md
# MAGIC - Age - I did not check this against the codelist

# COMMAND ----------

display(df_data["AGE"].value_counts())

# COMMAND ----------

# MAGIC %md
# MAGIC - Wealth - I did not check this against the codelist

# COMMAND ----------

display(df_data["WEALTH_QUINTILE"].value_counts())

# COMMAND ----------

# MAGIC %md
# MAGIC - UNIT_MEASURE - unexpected blanks

# COMMAND ----------

print((df_data["UNIT_MEASURE"].isnull()).sum())
print((df_data["UNIT_MEASURE"] == "").sum())
print(df_data.loc[df_data["UNIT_MEASURE"].isnull()]["INDICATOR"].isin(df_sel_ind["Code"]).sum())

# COMMAND ----------

# MAGIC %md
# MAGIC - Unit of measure - unexpected blanks

# COMMAND ----------

print((df_data["Unit of measure"].isnull()).sum())
print((df_data["Unit of measure"] == "").sum())
print(df_data.loc[df_data["Unit of measure"].isnull()]["INDICATOR"].isin(df_sel_ind["Code"]).sum())

# COMMAND ----------

# MAGIC %md
# MAGIC - Time_Period - unexpected blanks

# COMMAND ----------

print((df_data["TIME_PERIOD"].isnull()).sum())
print((df_data["TIME_PERIOD"] == "").sum())
print(df_data.loc[df_data["TIME_PERIOD"].isnull()]["INDICATOR"].isin(df_sel_ind["Code"]).sum())

# COMMAND ----------

# MAGIC %md
# MAGIC - OBS_VALUE - unexpected blanks

# COMMAND ----------

print((df_data["OBS_VALUE"].isnull()).sum())
print((df_data["OBS_VALUE"] == "").sum())
print(df_data.loc[df_data["OBS_VALUE"].isnull()]["INDICATOR"].isin(df_sel_ind["Code"]).sum())

# COMMAND ----------

## Old dataset
# df_data.loc[df_data["OBS_VALUE"].isnull()]

# COMMAND ----------

# MAGIC %md
# MAGIC - DATA_SOURCE - blanks

# COMMAND ----------

print((df_data["DATA_SOURCE"].isnull()).sum())
print((df_data["DATA_SOURCE"] == "").sum())
print(df_data.loc[df_data["DATA_SOURCE"].isnull()]["INDICATOR"].isin(df_sel_ind["Code"]).sum())

# COMMAND ----------

# MAGIC %md
# MAGIC ---

# COMMAND ----------

# MAGIC %md
# MAGIC # Check is not possible to filter on API call for optional variables (attributes) in additional to mandatory variables (dimensions)

# COMMAND ----------

url_orig = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/NUTRITION/.NT_ANT_WHZ_NE2._T...._T._T?format=sdmx-csv"

# url_test = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/NUTRITION/.NT_ANT_WAZ_NE2." + "."*50 + "?format=sdmx-csv"

# pos_var = 19
# url_test = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/NUTRITION/.NT_ANT_WAZ_NE2." + "."*(pos_var-3) + "1" + "?format=sdmx-csv"

df_orig = pd.read_csv(url_orig, dtype=str)

print(df_orig["DATA_SOURCE_PRIORITY:Data source priority"].isnull().sum())
display(df_orig["DATA_SOURCE_PRIORITY:Data source priority"].value_counts())
print()

# url_test = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/NUTRITION/.NT_ANT_WAZ_NE2._T...._T._T...........T............?format=sdmx-csv"

url_test = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/data/NUTRITION/.NT_ANT_WAZ_NE2._T...._T._T.2020?format=sdmx-csv&c[DATA_SOURCE_PRIORITY]=1"

df_test = pd.read_csv(url_test, dtype=str)
display(df_test["DATA_SOURCE_PRIORITY:Data source priority"].value_counts())

# COMMAND ----------

df_orig["SEX:Sex"].value_counts()

# COMMAND ----------

url_dsd = "https://sdmx.data.unicef.org/ws/public/sdmxapi/rest/dataflow/all/NUTRITION/latest/?format=sdmx-json&detail=full&references=all"

r = requests.get(url_dsd)

r.json()

# COMMAND ----------

len(df_orig.columns)

# COMMAND ----------

