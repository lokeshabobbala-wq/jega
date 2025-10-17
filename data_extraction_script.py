 # ***********************************************************************
#                            FILE OVERVIEW
# ***********************************************************************
# This file implements a framework for automating data extractions 
# from various sources (Hana, Sql server).
# Key Features:
# 1. Region-based scheduling for data extraction files.
# 2. Email alert mechanisms if files are not generated on time.
# 3. Audit logging to track processing activities.


import yaml
import os
import shutil
import re
import logging
import pyodbc
import json
import logging
import sys
import hashlib
from datetime import datetime,timedelta
from datetime import time
from email.mime.text import MIMEText
from email.mime.application import MIMEApplication
from email.mime.multipart import MIMEMultipart
import smtplib
import os 
import pandas as pd
from dateutil import parser
from glob import glob
from cryptography.fernet import Fernet
import warnings
import win32com.client as win32  # pywin32 module
import traceback

  


# ***********************************************************************
#                            CLASS DEFINITION
# ***********************************************************************

class data_extraction :
    """
    Handles file extraction and processing workflows for different regions.

    Attributes:
        config_path (str): Path to the YAML configuration file.
        time_config (dict): Configuration loaded from the YAML file.
        region (str): Current region (APJ, AMS, EMEA) based on time.
    """
    def __init__(self, config_path):
        self.config_path = config_path
        self.time_config = self.read_SLA_time_yaml_file()

        if not self.time_config:
            raise ValueError("No valid timing configuration found for region")
            
        self.APJ_Start_time = self.time_config.get("APJ_Start_time", 0)
        self.APJ_End_time = self.time_config.get("APJ_End_time", 0)
        self.AMS_Start_time = self.time_config.get("AMS_Start_time", 0)
        self.AMS_End_time = self.time_config.get("AMS_End_time", 0)
        self.EMEA_Start_time = self.time_config.get("EMEA_Start_time", 0)
        self.EMEA_End_time = self.time_config.get("EMEA_End_time", 0)
        self.base_directory = self.time_config.get("base_directory", "")  
        self.reprocess_folder_path =  self.time_config.get("reprocess_folder_path", "")        
        self.key_path = self.time_config.get("key_path", "")
        self.get_timestamp_file = self.time_config.get("get_timestamp_file", "")
        self.success = self.time_config.get("success", "")
        self.failure = self.time_config.get("failure", "")
        self.smtp_server = self.time_config.get("smtp_server", "")
        self.port = self.time_config.get("port", 0)
        self.sender_email = self.time_config.get("sender_email", "")
        self.receiver_email = self.time_config.get("receiver_email", "")
        self.cc_email = self.time_config.get("cc_email", "")
        self.subject = self.time_config.get("subject", "")
        self.Env = self.time_config.get("Env", "")        

    # ***********************************************************************
    #                            REGION-BASED LOGIC
    # ***********************************************************************

    def get_region_by_time(self, APJ_Start_time, APJ_End_time, AMS_Start_time, AMS_End_time, EMEA_Start_time, EMEA_End_time):
        """
        Determines the current region based on the current time.
        Supports region time windows that span past midnight (e.g., 19 to 1).
        """
        try:
            now = datetime.now().time()
            current_hour = now.hour
    
            def is_within_range(start, end):
                return start <= current_hour < end if start < end else current_hour >= start or current_hour < end
    
            if is_within_range(EMEA_Start_time, EMEA_End_time):
                return "EMEA"
            elif is_within_range(APJ_Start_time, APJ_End_time):
                return "APJ"
            elif is_within_range(AMS_Start_time, AMS_End_time):
                return "AMS"
            else:
                return False
        except Exception as e:
            logging.error(f"Error determining region: {e}")
            return False
        

    # ***********************************************************************
    #                        CONFIGURATION HANDLING
    # ***********************************************************************
    
    def read_SLA_time_yaml_file(self):
        """
        Reads the SLA timing configuration from a YAML file.

        Returns:
            dict: YAML configuration data.
        """
        try:
            with open(self.config_path, 'r') as file:
                data = yaml.safe_load(file)
                return data
        except Exception as e:
            print(f"Error reading YAML file: {e}")
            return None

    # ***********************************************************************
    #                            AUDIT LOGGING
    # ***********************************************************************
    
    def setup_logging(self):
        """
        Sets up logging for the current run, creating a log file.
        """
        try:
            log_dir = os.path.join(self.base_directory, "logs")
            os.makedirs(log_dir, exist_ok=True)

            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            log_filename = os.path.join(log_dir, f"{self.region}_data_extraction_log_{timestamp}.log")

            logging.basicConfig(
                level=logging.INFO,
                format="%(asctime)s - %(levelname)s - %(message)s",
                handlers=[
                    logging.FileHandler(log_filename, encoding="utf-8"),
                    logging.StreamHandler()
                ]
            )
            logging.info(f"Log file created: {log_filename}")
        except Exception as e:
            print(f"Error setting up logging: {e}")



    def is_allowed_today(self,exclude_days):
        """
        Determines if today is allowed for processing based on excluded days.

        Args:
            exclude_days (list): List of days to exclude.

        Returns:
            bool: True if today is allowed, False otherwise.
        """
        try:
            today = datetime.today().strftime("%A")
            return today not in exclude_days   
        except Exception as e:
            print(f"Error in function is_allowed_today: {e}")
            
            

    # ***********************************************************************
    #                      CONFIGURATION VALIDATION
    # ***********************************************************************
    
    def load_config_from_db(self, region):
        """
        Loads the configuration for a specific region from the database.
    
        Args:
            region (str): The region name.
    
        Returns:
            list or None: Configuration entries for the region, or None if DB connection fails.
        """
        try:
            conn = pyodbc.connect(f"DRIVER={'ODBC Driver 17 for SQL Server'};SERVER={'10.82.60.148'};UID={'dev_audit_usr'};PWD={'1J45Aw<brVqY_*}w'}")
            cursor = conn.cursor()
    
            query = """
                SELECT * FROM dbo.sc360_data_extraction_config 
                WHERE is_active_flag = 'Y' AND region = ? 
                AND (
                    (CAST(min_hour AS TIME) <= DATEADD(HOUR, 0, CAST(max_hour AS TIME)) AND
                    CAST(GETDATE() AS TIME) BETWEEN CAST(min_hour AS TIME) AND DATEADD(HOUR, 0, CAST(max_hour AS TIME)))
                    OR
                    (CAST(min_hour AS TIME) > DATEADD(HOUR, 0, CAST(max_hour AS TIME)) AND
                    (CAST(GETDATE() AS TIME) >= CAST(min_hour AS TIME) OR 
                    CAST(GETDATE() AS TIME) <= DATEADD(HOUR, 0, CAST(max_hour AS TIME))))
                )
                ORDER BY file_id ASC;
            """
    
            cursor.execute(query, (region,))
            columns = [column[0] for column in cursor.description]
            file_entries = [dict(zip(columns, row)) for row in cursor.fetchall()]
    
            cursor.close()
            conn.close()
    
            return file_entries
    
        except Exception as e:
            logging.error(f"Error loading config from DB: {e}")
            self.send_email_connection_exception(self.Env, self.sender_email, self.receiver_email,self.cc_email, self.smtp_server, self.port,self.subject, f"DB connection error: {e}")
            return None

    def load_config_from_db_using_src_file(self, region, filename):
        """
        Loads the configuration for a specific region from the database.
    
        Args:
            region (str): The region name.
            filename (str): The filename passed as input.
    
        Returns:
            list: Configuration entries for the region.
        """
        try:
            import pyodbc
            import logging

            file_id = self.extract_number(filename)
            logging.info(f"file_id: {file_id}")
            
    
            # Step 1: Connect to your SQL Server database
            conn = pyodbc.connect(
                "DRIVER={ODBC Driver 17 for SQL Server};"
                "SERVER=10.82.60.148;"
                "UID=dev_audit_usr;"
                "PWD=1J45Aw<brVqY_*}w"
            )
            cursor = conn.cursor()
    
            # Step 2: Run the query to fetch config rows for the region
            query = """
                SELECT * 
                FROM dbo.sc360_data_extraction_config
                WHERE is_active_flag = 'Y' and file_id = ? and region = ?
            """
            cursor.execute(query, (file_id,region,))
    
            # Step 3: Map rows to dicts
            columns = [column[0] for column in cursor.description]
            file_entries = [dict(zip(columns, row)) for row in cursor.fetchall()]
    
            cursor.close()
            conn.close()
    
            return file_entries
    
        except Exception as e:
            logging.error(f"Error : {e}")
            self.send_email_connection_exception(self.Env, self.sender_email, self.receiver_email,self.cc_email, self.smtp_server, self.port,self.subject, f"{e}")
            return None

    def get_db_connection(self,data_source,db_cnxn):
        
        try:
            with open(self.key_path + 'key.key', 'rb') as file:
                key = file.read()
    
            with open(self.key_path + db_cnxn + '_creds.encrypted', 'rb') as file:
                encrypted_creds = file.read()
    
            fernet = Fernet(key)
            decrypted_creds = fernet.decrypt(encrypted_creds)
            creds = decrypted_creds.decode()
            dns, username, password = creds.split(':')
    
            if data_source == 'HANA':
                cnxn = pyodbc.connect('DRIVER={HDBODBC}', SERVERNODE=dns + ':30015', uid=username, pwd=password)
            elif data_source == 'SQL SERVER':
                #cnxn = pyodbc.connect('DRIVER={ODBC Driver 17 for SQL Server}', SERVER=dns, UID=username, PWD=password)
                cnxn = pyodbc.connect('DSN=ARUBASC360_REPOS;autocommit=True;UID=sjc_lasr;PWD=Welcometexas@1985')
            elif data_source == 'VERTICA':
                cnxn = pyodbc.connect('DRIVER={Vertica}', server=dns, port='5433', DATABASE=username, UID=username, PWD=password)
            else:
                raise ValueError(f"Unsupported data source: {data_source}")
    
            logging.info("Connection established for: " + data_source)
            return cnxn
    
        except Exception as e:
            logging.error("Unable to establish DB connection with error: {}".format(e))
            #Audit table population
            self.delete_audit_log()
            extracted_data_count=0
            self.insert_audit_log(self.failure,extracted_data_count,f"{e}",datetime.now())
            self.send_email_exception(self.Env, self.sender_email, self.receiver_email,self.cc_email, self.smtp_server, self.port,self.subject, f"Unable to establish DB connection for {self.data_source}: {e}")
            raise
       
    
    
    def save_file(self, intermediatefile_path, sheet_name, file_format_extension, df):
        try:
            if df.empty:
                logging.warning("DataFrame is empty. No data to save.")
                return
    
            if file_format_extension in ['.xls', '.xlsx', '.xlsm', '.xlsb']:
                with pd.ExcelWriter(intermediatefile_path, engine="xlsxwriter") as writer:
                    df.to_excel(writer, sheet_name=sheet_name, header=True, index=False)
                logging.info("Data retrieved and Excel file saved successfully!")
    
            elif file_format_extension == '.csv':
                df.to_csv(intermediatefile_path, index=False)
                logging.info("Data retrieved and CSV file saved successfully!")
    
            else:
                error_msg = f"Unsupported file extension: {file_format_extension}"
                logging.error(error_msg)
                raise ValueError(error_msg)
    
        except Exception as e:
            logging.error("An exception occurred while saving the output file: " + str(e))
            raise
      
    
    def time_save_file(self, intermediatefile_path, sheet_name, file_format_extension, get_timestamp_file, df, time_config):
        try:
            if file_format_extension in ['.xls', '.xlsx', '.xlsm', '.xlsb']:
                with pd.ExcelWriter(intermediatefile_path, engine="xlsxwriter") as writer:
                    df.to_excel(writer, sheet_name=sheet_name, header=True, index=False)
                logging.info(f"Excel file saved successfully at {intermediatefile_path}")
    
            elif file_format_extension == '.csv':
                df.to_csv(intermediatefile_path, index=False)
                logging.info(f"CSV file saved successfully at {intermediatefile_path}")
    
            else:
                error_msg = f"Unsupported file extension: {file_format_extension}"
                logging.error(error_msg)
                raise ValueError(error_msg)
    
            # Save updated timestamp
            with open(get_timestamp_file, 'w') as f:
                yaml.dump(time_config, f)
            logging.info("Timestamp updated successfully")
    
        except Exception as e:
            logging.error(f"Exception occurred while saving file or updating timestamp: {str(e)}")
            raise
   
    
    def snapshot_data_extract_to_file(self, sqlquery_path, intermediatefile_path, sheet_name, file_format_extension, cnxn):
        df = None
        try:
            with open(sqlquery_path, 'r') as queryfile:
                query = queryfile.read()
    
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                df = pd.read_sql(query, cnxn)
                logging.info(f"Total rows extracted: {len(df)}")
                logging.info("SQL query executed successfully.")
    
            if df.empty:
                logging.warning(f"extracted_data_count is zero. Skipping file extraction  for the {self.file_name}.Pls check")
                self.delete_audit_log()
                extracted_data_count=0
                self.insert_audit_log(self.failure,extracted_data_count,f"{self.data_source} Query returned no data for {self.file_name}",datetime.now())
                self.send_email_exception(self.Env, self.sender_email, self.receiver_email,self.cc_email, self.smtp_server, self.port,self.subject, f"Query returned no data for {self.file_name}.Pls check")
                return 0
    
        except Exception as e:
            logging.error(f"Exception occurred during SQL execution " + str(e))
            self.delete_audit_log()
            extracted_data_count=0
            self.insert_audit_log(self.failure,extracted_data_count,f"{self.data_source} Query failed during {self.file_name} SQL execution. Error: {str(e)}", datetime.now())
            self.send_email_exception(self.Env, self.sender_email, self.receiver_email,self.cc_email, self.smtp_server, self.port,self.subject, 
            f"{self.data_source} Query failed during {self.file_name} SQL execution. Error: {str(e)}. Please check.")
            return 0
    
        finally:
            cnxn.close()
            logging.info("Database connection closed.")
    
        # Separate try block for file saving
        try:
            logging.info(f"Saving file to: {intermediatefile_path}")
            self.save_file(intermediatefile_path, sheet_name, file_format_extension, df)
            logging.info("File extracted and saved successfully.")
            return len(df)
        except Exception as e:
            logging.error("Exception occurred while saving the file through time_save_file: " + str(e))
            self.delete_audit_log()
            self.insert_audit_log(self.failure,f"{len(df)}",f"Exception occurred while saving the output file: {str(e)}", datetime.now())
            self.send_email_exception(self.Env, self.sender_email, self.receiver_email,self.cc_email, self.smtp_server, self.port,self.subject, 
            f"Exception occurred while saving the output file: {str(e)}. Please check.")
            return 0       
        
    
    def delta_data_extract_to_file(self, sqlquery_path, intermediatefile_path, sheet_name, file_format_extension, get_timestamp_file, cnxn):
        df = None
        time_config = None
    
        try:
            with open(sqlquery_path, 'r') as queryfile:
                query = queryfile.read()
    
            with open(get_timestamp_file, 'r') as f:
                time_config = yaml.safe_load(f)
                End_time = time_config[f'{self.file_name}']
                logging.info(f"Executing it for time: {End_time}")
    
            with warnings.catch_warnings():
                warnings.simplefilter("ignore")
                df = pd.read_sql(query.replace('{now}', str(End_time)), cnxn)
                logging.info(f"Total rows extracted: {len(df)}")
                logging.info("SQL query executed successfully.")
    
            if df.empty:
                logging.warning(f"extracted_data_count is zero. Skipping file extraction  for the {self.file_name}.Pls check")
                self.delete_audit_log()
                extracted_data_count=0
                self.insert_audit_log(self.failure,extracted_data_count,f"{self.data_source} Query returned no data for {self.file_name}",datetime.now())
                self.send_email_exception(self.Env, self.sender_email, self.receiver_email,self.cc_email, self.smtp_server, self.port,self.subject, f"Query returned no data for {self.file_name}.Pls check")
                return 0
    
            logging.info("SQL query executed successfully.")
            time_config[f'{self.file_name}'] = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    
        except Exception as e:
            logging.error(f"Exception occurred during SQL execution " + str(e))
            self.delete_audit_log()
            extracted_data_count=0
            self.insert_audit_log(self.failure,extracted_data_count,f"{self.data_source} Query failed during {self.file_name} SQL execution. Error: {str(e)}", datetime.now())
            self.send_email_exception(self.Env, self.sender_email, self.receiver_email,self.cc_email, self.smtp_server, self.port,self.subject, 
            f"{self.data_source} Query failed during {self.file_name} SQL execution. Error: {str(e)}. Please check.")
            return 0
    
        finally:
            cnxn.close()
            logging.info("Database connection closed.")
    
        # Separate try block for saving the file
        try:
            logging.info(f"Saving file to: {intermediatefile_path}")
            self.time_save_file(intermediatefile_path, sheet_name, file_format_extension, get_timestamp_file, df, time_config)
            logging.info("File extracted successfully.")
            return len(df)
        except Exception as e:
            logging.error("Exception occurred while saving the file through time_save_file: " + str(e))
            self.delete_audit_log()
            self.insert_audit_log(self.failure,f"{len(df)}",f"Exception occurred while saving the output file: {str(e)}", datetime.now())
            self.send_email_exception(self.Env, self.sender_email, self.receiver_email,self.cc_email, self.smtp_server, self.port,self.subject, 
            f"Exception occurred while saving the output file: {str(e)}. Please check.")
            return 0




    
    def get_extraction_config(self, file_config):
        """
        Extracts configuration details for file processing.

        Args:
            file_config (dict): Configuration for the file.
        """
        
        try:           
            self.file_id = file_config.get("file_id", "NA")
            self.data_source = file_config.get("data_source", "NA")
            self.file_name = file_config.get("file_name", "NA")
            self.sql_file_name = file_config.get("sql_file_name", "NA")
            self.sql_file_path = file_config.get("sql_file_path", "NA")
            self.intermediate_path = file_config.get("intermediate_path", "NA")
            self.output_file_name = file_config.get("output_file_name", "NA")
            self.file_format_extension = file_config.get("file_format_extension", "NA")
            self.param_required = file_config.get("param_required", "NA")
            self.sheet_name = file_config.get("sheet_name", "NA")
            self.output_path = file_config.get("output_path", "NA")
            self.exclude_days = file_config.get("exclude_days","NA")
            self.db_cnxn = file_config.get("db_cnxn","NA")
            self.min_hour = int(file_config.get("min_hour", "00:00").split(":")[0])
            self.max_hour = int(file_config.get("max_hour", "23:59").split(":")[0])
            self.time_window_label=file_config.get("time_window_label","NA")
            
            # Combine path and filename for sql server
            self.sqlquery_path = os.path.join(self.sql_file_path, self.sql_file_name)
            
            
            if not os.path.exists(self.intermediate_path):
                os.makedirs(self.intermediate_path)
                logging.info(f"Created intermediate path: {self.intermediate_path}")

            
            # Combine intermediate_path path and filename for output file generation
            self.intermediatefile_path = os.path.join(self.intermediate_path, self.output_file_name)
            
                       
        except Exception as e:
            logging.warning(f"Error in get_extraction_config: {e}")
            return True
    
    
    
    def convertFiles(self,fileList):
        """
        Converts supported Excel or CSV files to .xlsb format in the same directory.
        Supported formats: .xls, .xlsx, .xlsm, .csv
        """
        xlApp = win32.Dispatch('Excel.Application')
        xlApp.Visible = False
        xlApp.ScreenUpdating = False
        xlApp.DisplayAlerts = False
        try:
            for file in fileList:
                if not os.path.exists(file):
                    logging.warning(f"File not found: {file}")
                    continue
    
                ext = os.path.splitext(file)[1].lower()
                if ext not in ['.xls', '.xlsx', '.xlsm', '.csv']:
                    logging.info(f"Skipping unsupported file format: {file}")
                    continue
    
                tgtPath = os.path.splitext(file)[0] + '.xlsb'
                try:
                    wb = xlApp.Workbooks.Open(Filename=file, ReadOnly=True)
                    wb.SaveAs(Filename=tgtPath, FileFormat=50)  # 50 = xlExcel12 (.xlsb)
                    wb.Close(False)
                    logging.info(f"Converted {file} to {tgtPath}")
                except Exception as e:
                    logging.error(f"Error converting {file}: {e}")
                    raise
        finally:
            xlApp.Quit()
            logging.info("Excel application closed.")
    
    
    def copy_intermediate_to_target(self, intermediate_path, target_folder,extracted_data_count):
        """
        Copies the latest file to the target and archive folders.

        Args:
            intermediate_path (str): Path to the file.
            target_folder (str): Target folder path.
        """
        try:
            shutil.copy2(intermediate_path, target_folder)
            logging.info(f"Copied to target folder: {target_folder}")

        except Exception as e:
            logging.error(f"Error in copy_latest_to_target: {e}")
            self.delete_audit_log()
            self.insert_audit_log(self.failure,extracted_data_count,f"Exception occurred while copy_latest_to_target: {e}", datetime.now())
            self.send_email_exception(self.Env, self.sender_email, self.receiver_email,self.cc_email, self.smtp_server, self.port,self.subject, 
            f"Exception occurred while copy_latest_to_target: {e}. Please check.")
            raise
    
    
    
    def insert_audit_log(self, execution_status, extracted_data_count, error_msg="", run_date=None):
        """
        Inserts an entry into the audit log database.

        Args:
            execution_status (str): Status of execution (Success/Failure).
            error_msg (str): Error message, if any.
            run_date (datetime): Date and time of execution.
        """
        try:
            run_date = run_date or datetime.now()
    
            # DB connection - adjust as needed
            conn = pyodbc.connect(f"DRIVER={'ODBC Driver 17 for SQL Server'};SERVER={'10.82.60.148'};UID={'dev_audit_usr'};PWD={'1J45Aw<brVqY_*}w'}")
            cursor = conn.cursor()
    
            # SQL insert query
            insert_query = """
                INSERT INTO dbo.sc360_data_extraction_log
                (file_id, region, data_source, file_name, time_window_label,extracted_data_count, execution_status, error_msg, run_date)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """
    
            cursor.execute(insert_query, (
                self.file_id,
                self.region,
                self.data_source,
                self.file_name,
                self.time_window_label,
                extracted_data_count,
                execution_status,
                error_msg,
                run_date
            ))
            conn.commit()
    
            logging.info("Audit log entry inserted successfully.")
    
            cursor.close()
            conn.close()
    
        except Exception as e:
            logging.error(f"Failed to insert audit log: {e}")
    
    
    def insert_process_log(self, execution_status, which_region, error_msg="", run_date=None):
        """
        Inserts an entry into the audit log database.

        Args:
            execution_status (str): Status of execution (Success/Failure).
            error_msg (str): Error message, if any.
            run_date (datetime): Date and time of execution.
        """
        try:
            run_date = run_date or datetime.now()
    
            # DB connection - adjust as needed
            conn = pyodbc.connect(f"DRIVER={'ODBC Driver 17 for SQL Server'};SERVER={'10.82.60.148'};UID={'dev_audit_usr'};PWD={'1J45Aw<brVqY_*}w'}")
            cursor = conn.cursor()
    
            # SQL insert query
            insert_query = """
                INSERT INTO dbo.sc360_data_extraction_log
                (file_id, region, data_source, file_name, time_window_label,extracted_data_count, execution_status, error_msg, run_date)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """
    
            cursor.execute(insert_query, (
                0,
                self.region,
                'NA',
                which_region,
                "00:00",
                0,
                execution_status,
                error_msg,
                run_date
            ))
            conn.commit()
    
            logging.info("insert_process_log log entry inserted successfully.")
    
            cursor.close()
            conn.close()
    
        except Exception as e:
            logging.error(f"Failed to insert insert_process_log log: {e}")
 
 

    def update_process_log(self, execution_status, which_region, error_msg="", run_date=None):
        """
        Inserts an entry into the audit log database.

        Args:
            execution_status (str): Status of execution (Success/Failure).
            error_msg (str): Error message, if any.
            run_date (datetime): Date and time of execution.
        """
        try:
            run_date = run_date or datetime.now()
    
            # DB connection - adjust as needed
            conn = pyodbc.connect(f"DRIVER={'ODBC Driver 17 for SQL Server'};SERVER={'10.82.60.148'};UID={'dev_audit_usr'};PWD={'1J45Aw<brVqY_*}w'}")
            cursor = conn.cursor()
    
            # Step 1: Disable the SQL SERVER DB Connection
            update_query1 = f"""
                UPDATE dbo.sc360_data_extraction_log
                SET execution_status = ?, run_date = ?
                WHERE file_name = {which_region}  and CAST(run_date as Date) = CAST(? As Date) and execution_status ='In-Progress'
            """
            cursor.execute(update_query1,execution_status,run_date,run_date)
            conn.commit()
    
            logging.info("update_process_log log entry inserted successfully.")
    
            cursor.close()
            conn.close()
    
        except Exception as e:
            logging.error(f"Failed to  update_process_log log: {e}")
            
            
    def update_process_log(self, execution_status, which_region, error_msg="", run_date=None):
        """
        Updates the audit log entry in the database.
    
        Args:
            execution_status (str): Status of execution (Success/Failure).
            which_region (str): Region name used in file_name.
            error_msg (str): Error message, if any.
            run_date (datetime): Date and time of execution.
        """
        try:
            run_date = run_date or datetime.now()
    
            # DB connection - replace with actual credentials
            conn = pyodbc.connect(f"DRIVER={'ODBC Driver 17 for SQL Server'};SERVER={'10.82.60.148'};UID={'dev_audit_usr'};PWD={'1J45Aw<brVqY_*}w'}")
            cursor = conn.cursor()
    
            update_query = """
                UPDATE dbo.sc360_data_extraction_log
                SET execution_status = ?, error_msg = ?, run_date = ?
                WHERE file_name = ? 
                AND CAST(run_date AS DATE) = CAST(? AS DATE)
                AND execution_status = 'In-Progress'
            """
    
            cursor.execute(update_query, (
                execution_status,
                error_msg,
                run_date,
                which_region,
                run_date
            ))
    
            conn.commit()
            logging.info("update_process_log updated successfully.")
    
        except Exception as e:
            logging.error(f"Failed to update process log: {e}")
    
        finally:
            try:
                cursor.close()
                conn.close()
            except:
                pass        
                
 
 
 
 
    def delete_audit_log(self):
        """
        Deletes failed audit log entries for the current file and region.
        """
        try:
    
            # DB connection - adjust as needed
            conn = pyodbc.connect(f"DRIVER={'ODBC Driver 17 for SQL Server'};SERVER={'10.82.60.148'};UID={'dev_audit_usr'};PWD={'1J45Aw<brVqY_*}w'}")
            cursor = conn.cursor()
    
            # SQL insert query
            delete_query = f"""
                delete from  dbo.sc360_data_extraction_log where file_id = ? and region = ? and  file_name = ? and data_source = ? and CAST(run_date as Date) = CAST(? As Date) and time_window_label= ? and execution_status = 'Failed' 
            """
    
            cursor.execute(delete_query, (
                self.file_id,
                self.region,
                self.file_name,
                self.data_source,
                datetime.now(),
                self.time_window_label
            ))
            conn.commit()
    
            logging.info("Audit log entry deleted successfully.")
    
            cursor.close()
            conn.close()
    
        except Exception as e:
            logging.error(f"Failed to delete audit log: {e}")
 
    
    def send_email_connection_exception(self,Env,sender_email, receiver_email, cc_email, smtp_server, port, subject,error_msg):
        """
        Sends an email notification.
    
        Args:
            sender_email (str): Sender's email address.
            receiver_email (str): Recipient's email address.
            cc_email (str): CC email addresses.
            smtp_server (str): SMTP server address.
            port (int): SMTP server port.
            subject (str): Email subject.
            hana_table_name (str): File name being processed.
        """
        try:
            today = datetime.today().date()
            currentdate = today.strftime("%Y-%m-%d")
            msg = MIMEMultipart()
            msg["Subject"] = "["+Env+"]"+ "-" + " "+f"{subject}" + " " + "While connecting DB" + "-" +f"{currentdate}"
            msg["From"] = sender_email
            msg["To"] = receiver_email
            msg["CC"] = cc_email
            
            dynamic_content = """
            <html>
            <body>
                <p>Hello Everyone,</p>
                <p>This is to inform you that the data extraction failed due to exception {}.</p>
                                    <p>Thanks,
                <br>Aurba SC360 Team</p>                    
            </body>
            </html>
            """.format(f'<b>{error_msg}</b>')
            
    
            recipients = receiver_email.split(",")
            cc = cc_email.split(",")
            addrs = recipients + cc
            bodytext = MIMEText(dynamic_content, "html")
            msg.attach(bodytext)
    
            with smtplib.SMTP(smtp_server, port) as server:
                server.sendmail(sender_email, addrs, msg.as_string())
    
            logging.info("Email sent successfully.")
    
        except Exception as e:
            logging.error(f"Failed to send mail using send_email_exception: {str(e)}") 
    
    
    def send_email_exception(self,Env,sender_email, receiver_email, cc_email, smtp_server, port, subject,error_msg):
        """
        Sends an email notification.
    
        Args:
            sender_email (str): Sender's email address.
            receiver_email (str): Recipient's email address.
            cc_email (str): CC email addresses.
            smtp_server (str): SMTP server address.
            port (int): SMTP server port.
            subject (str): Email subject.
            hana_table_name (str): File name being processed.
        """
        try:
            today = datetime.today().date()
            currentdate = today.strftime("%Y-%m-%d")
            msg = MIMEMultipart()
            msg["Subject"] = "["+Env+"]"+ "-" + " "+f"{subject}" + " " + "for" +" "+ f"{self.file_name}"+ "-" +f"{currentdate}"
            msg["From"] = sender_email
            msg["To"] = receiver_email
            msg["CC"] = cc_email
            
            dynamic_content = """
            <html>
            <body>
                <p>Hello Everyone,</p>
                <p>This is to inform you that the data extraction failed for  the file {} for the time slot {}.</p>
                        <p>So skipping the data extraction  for file due to exception {}.</p>
                                    <p>Thanks,
                <br>Aurba SC360 Team</p>                    
            </body>
            </html>
            """.format(f'<b>{self.file_name}</b>',f'<b>{self.time_window_label}</b>',f'<b>{error_msg}</b>')
            
    
            recipients = receiver_email.split(",")
            cc = cc_email.split(",")
            addrs = recipients + cc
            bodytext = MIMEText(dynamic_content, "html")
            msg.attach(bodytext)
    
            with smtplib.SMTP(smtp_server, port) as server:
                server.sendmail(sender_email, addrs, msg.as_string())
    
            logging.info("Email sent successfully.")
    
        except Exception as e:
            logging.error(f"Failed to send mail using send_email_exception: {str(e)}")
    
    def extract_number(self,filename):
        try:
            # Remove the file extension
            file_base = os.path.splitext(filename)[0]
            # Split by '_' and extract the last part
            extracted_number = file_base.split('_')[-1]
            
            # Ensure extracted part is a valid number
            if extracted_number.isdigit():
                return int(extracted_number)  # Convert to integer if needed
            else:
                raise ValueError("No valid file id found in the filename")
                logging.warning("No valid file id found in the filename")
        except Exception as e:
            logging.error(f"Error: {e}")
            return 0  # Return None or any default value in case of error
    
    def run_data_extraction(self, file_config,msg):
        """
        Executes the data extraction workflow for a specified file configuration.
    
        This method performs the following steps:
        1. Logs the start of the extraction process.
        2. Loads extraction parameters from the provided configuration.
        3. Establishes a database connection.
        4. Executes either snapshot or delta data extraction based on configuration.
        5. Validates the extracted data count.
        6. Converts the intermediate file to `.xlsb` format if required.
        7. Copies the final file to the output directory.
        8. Inserts audit logs for successful extraction.
        9. Handles and logs any errors encountered during the process.
    
        Args:
            file_config (dict): Dictionary containing configuration details for the file,
                                including file name, format, query path, and other metadata.
    
        Raises:
            Logs errors internally and continues execution. Critical failures are logged
            and reported via email if necessary.
        """
        try:
            logging.info("********************************************************************")
            logging.info(f"*** Data Extracton started for: {file_config['file_name']} ***")
            
            
            self.get_extraction_config(file_config)
            
            #get the respective database connection  based on active data_source (ex: vertica, sql server ,hana)
            cnxn= self.get_db_connection(self.data_source,self.db_cnxn)


            if self.param_required == 'N':
                extracted_data_count=self.snapshot_data_extract_to_file(self.sqlquery_path, self.intermediatefile_path, self.sheet_name, self.file_format_extension,cnxn)
            else:
                extracted_data_count=self.delta_data_extract_to_file (self.sqlquery_path, self.intermediatefile_path, self.sheet_name, self.file_format_extension,self.get_timestamp_file,cnxn)
            
            
            if extracted_data_count == 0:
                return
            

            ##Convert to xlsb for certain files ##
            
            if self.file_format_extension in ['.xlsb']:
                logging.info("Conversion of .xlsb file ")
                xlfiletoconvert = [self.intermediatefile_path]
                try:
                    self.convertFiles(xlfiletoconvert)
                except Exception as e:
                    logging.error("Error in convertFiles: {}".format(e))
                    self.delete_audit_log()
                    self.insert_audit_log(self.failure,extracted_data_count,f"Error in convertFiles to xlsb format:: {format(e)}", datetime.now())
                    self.send_email_exception(self.Env, self.sender_email, self.receiver_email,self.cc_email, self.smtp_server, self.port,self.subject, 
                    f"Error in convertFiles to xlsb format: {format(e)}. Please check.")
                    
                           
                
            # Construct the correct source path
            target_file_path = os.path.join(self.intermediate_path, self.file_name + self.file_format_extension)
            
            if not os.path.exists(self.output_path):
                os.makedirs(self.output_path)
                logging.info(f"Created intermediate path: {self.output_path}")

            # Construct the target path
            final_path = os.path.join(self.output_path, self.file_name + self.file_format_extension)

            # Check and copy
            if os.path.exists(target_file_path):
                self.copy_intermediate_to_target(target_file_path, final_path,extracted_data_count)
                logging.info(f"Copying from {target_file_path} to {final_path}")
                
                #Audit table population
                self.delete_audit_log()
                self.insert_audit_log(self.success,extracted_data_count,msg,datetime.now())

                
                
                logging.info(f"*** Data Extracton completed for: {file_config['file_name']} ***")
                logging.info("********************************************************************")
            else:
                logging.error(f" expected target file not found in : {target_file_path}")
                self.delete_audit_log()
                self.insert_audit_log(self.failure,extracted_data_count,f"expected target file not found in {target_file_path}", datetime.now())
                self.send_email_exception(self.Env, self.sender_email, self.receiver_email,self.cc_email, self.smtp_server, self.port,self.subject, 
                f"expected target file not found  in{target_file_path}. Please check.")
   
           
        except Exception as e:
            logging.error(f"Error in run_data_extraction for {file_config['file_name']}: {e}")


    def fetch_files_from_reprocess_folder(self, reprocess_folder_path):
        """
        Retrieves the latest file from the SFTP server based on the file configuration.

        Args:
            file_config (dict): Configuration for the SFTP file.

        Returns:
            list: List of file paths retrieved from the SFTP server.
        """
        try:
            if not reprocess_folder_path or not os.path.isdir(reprocess_folder_path):
                logging.error(f"Source folder '{manual_folder_path}' does not exist or is not accessible.")
                return []
            
            logging.info(f"reprocess_folder_path: {reprocess_folder_path}")
            
            # Get the list of files in the source folder
            files = [
                os.path.join(reprocess_folder_path, f)
                for f in os.listdir(reprocess_folder_path)
                if os.path.isfile(os.path.join(reprocess_folder_path, f))
            ]

            if not files:
                logging.info("No files found in the reprocess_folder_path.")
                return []

            logging.info(f"Fetched {len(files)} files from reprocess folder: {reprocess_folder_path}")
            return files

        except Exception as e:
            logging.error(f"Error fetching files from reprocess folder: {e}")
            self.send_email_exception(self.Env, self.sender_email, self.receiver_email,self.cc_email, self.smtp_server, self.port,self.subject, 
            f"{reprocess_folder_path} reprocess_folder_path does not exist or is not accessible. Please check.")
            return []


    # ***********************************************************************#
    #                          MAIN EXECUTION FOR NORMAL FLOW                #
    # ***********************************************************************#
 
    def initialize_and_run(self):
        try:
            print(f"[Configured region] Running for region: {self.region}")
            self.setup_logging()
    
            file_entries = self.load_config_from_db(self.region)
            if file_entries is None:
                logging.error(f"Failed to load configuration for region: {self.region}. Aborting execution.")
                return
    
            if not file_entries:
                logging.info(f"No configuration found for region: {self.region}. Skipping execution.")
                return
    
            logging.info(f"[Configured region] Running for region: {self.region}")
            

            self.insert_process_log('In-Progress',f"Data Extraction - {self.region}","",datetime.now())
            for entry in file_entries:
                if not self.is_allowed_today(entry["exclude_days"]):
                    logging.info(f"Skipping {entry['file_name']} – as today is excluded.")
                    continue
                
                #files extraction starting here.
                self.file_name=entry['file_name']
                self.time_window_label=entry['time_window_label']
                try:
                    msg=""
                    self.run_data_extraction(entry,msg)
                except Exception as e:
                    error_msg = f"Error during data extraction for: {self.file_name}, region: {self.region}. Exception: {str(e)}"
                    logging.error(error_msg)
                    self.send_email_exception(self.Env, self.sender_email, self.receiver_email,self.cc_email, self.smtp_server, self.port,self.subject, error_msg)
                    continue
            
            self.update_process_log('Completed',f"Data Extraction - {self.region}","",datetime.now())
            
        except Exception as e:
            logging.error(f"Unhandled error in initialize_and_run: {e}")
            self.send_email_exception(self.Env, self.sender_email, self.receiver_email,self.cc_email, self.smtp_server, self.port,self.subject, f"error in initialize_and_run: {e}")

    
    
    # ***********************************************************************#
    #                          MAIN EXECUTION FOR REPROCESS FLOW             #
    # ***********************************************************************#
    
    def initialize_manual_run(self,region):
    
        try:
                        
            self.region = region
            self.setup_logging()

            logging.info("********************************************************************")
            logging.info(f"reprocess started for {self.region}")
            
            # Set the manual path from where files will be processed        
            reprocess_folder_path = os.path.join(self.reprocess_folder_path,self.region)
            os.makedirs(reprocess_folder_path, exist_ok=True)
                           
                
            # Fetch the list of files from the source SFTP folder
            file_list = self.fetch_files_from_reprocess_folder(reprocess_folder_path)
            files = [os.path.basename(f) for f in file_list]

            logging.info(f"files: {files}")
            
            # If no files are found, exit
            if not files: 
                logging.info("No files to process.")
                return
            
            logging.info("Get the metadata entries against each file")             
            all_file_entries = []
            
            for file in files:
                file_entries = self.load_config_from_db_using_src_file(self.region, file)
           
                
                if file_entries is None or not file_entries:
                    self.file_name= file
                    self.time_window_label=""
                    error_msg = f"No configuration found or Failed to load configuration for file: {self.file_name}, region: {self.region}"
                    logging.error(error_msg)
                    self.send_email_exception(self.Env, self.sender_email, self.receiver_email,self.cc_email, self.smtp_server, self.port,self.subject, error_msg)
                    continue

                logging.info(f" reprocess Running for  {file}")

                self.insert_process_log('In-Progress',f"Data Extraction - {self.region}","",datetime.now())
                
                for entry in file_entries:
                    self.file_name=entry['file_name']
                    self.time_window_label=entry['time_window_label']
                    should_delete_file = False
                    try:
                        msg="File extracted through reprocess flow(manually)"
                        self.run_data_extraction(entry,msg)
                        should_delete_file = True  # Only set to True if extraction succeeds
                    except Exception as e:
                        error_msg = f"Error during data extraction for: {self.file_name}, region: {self.region}. Exception: {str(e)}"
                        logging.error(error_msg)
                        # Check if it's a DB connection error
                        if "DB connection" in str(e) or "pyodbc" in str(e):
                            should_delete_file = False  # Don't delete file
                        else:
                            should_delete_file = True  # For other errors, maybe delete
                        self.send_email_exception(self.Env, self.sender_email, self.receiver_email,self.cc_email, self.smtp_server, self.port,self.subject, error_msg)
                        continue
                        
                        #delete the file that went reprocess
                    if should_delete_file:
                        file_path_to_remove = os.path.join(self.reprocess_folder_path, self.region, file)
                        if os.path.exists(file_path_to_remove):
                            os.remove(file_path_to_remove)
                            logging.info(f"Successfully removed file after reprocessing: {self.file_name}")
                        else:
                            logging.warning(f"File not found for deletion: {self.file_name}")
                
                self.update_process_log('Completed',f"Data Extraction - {self.region}","",datetime.now())
        
        except Exception as e:
            logging.error(f"Error in initialize_manual_run: {e}")
            self.send_email_exception(self.Env, self.sender_email, self.receiver_email,self.cc_email, self.smtp_server, self.port,self.subject, f"error in initialize_manual_run: {e}")
            

if __name__ == "__main__":
    # ***********************************************************************
    #                      START POINT OF EXECUTION
    # ***********************************************************************

    time_config_path = "D:\\HANA_Streaming_V2\\Data_extraction\\config\\file_extraction_config.yml"

    region = None
    manual_mode = None

    # Validate number of arguments
    if len(sys.argv) > 3:
        print(f"Incorrect number of arguments. Expected 0, 1, or 2. Got: {len(sys.argv) - 1}")
        sys.exit(1)

    # Case 1: No param → time window based
    if len(sys.argv) == 1:
        downloader = data_extraction(time_config_path)
        region = downloader.get_region_by_time(
            downloader.APJ_Start_time, downloader.APJ_End_time,
            downloader.AMS_Start_time, downloader.AMS_End_time,
            downloader.EMEA_Start_time, downloader.EMEA_End_time
        )
        if not region:
            print("Current time is outside all defined region windows. Exiting.")
            sys.exit(0)
        downloader.region = region
    # Case 2: One param → WW only
    elif len(sys.argv) == 2:
        input_param = sys.argv[1].upper()
        if input_param != "WW":
            print(f"Invalid single parameter. Only 'WW' is allowed. Got: {input_param}")
            sys.exit(1)
        downloader = data_extraction(time_config_path)
        downloader.region = input_param

    # Case 3: Two params → region + 'Y'
    elif len(sys.argv) == 3:
        region_param = sys.argv[1].upper()
        manual_flag = sys.argv[2].upper()
        valid_regions = ["APJ", "AMS", "EMEA", "WW"]

        if region_param not in valid_regions:
            print(f"Invalid region passed: {region_param}")
            sys.exit(1)
        if manual_flag != "Y":
            print(f"Invalid manual flag passed: {manual_flag}. Expected 'Y'.")
            sys.exit(1)

        downloader = data_extraction(time_config_path)
        downloader.region = region_param
        downloader.manual_mode = manual_flag

    # Execute based on mode
    if getattr(downloader, 'manual_mode', None) == "Y":
        print("Running in manual mode.")
        downloader.initialize_manual_run(downloader.region)
    else:
        print(f"Running in automatic mode for region: {downloader.region}")
        downloader.initialize_and_run()