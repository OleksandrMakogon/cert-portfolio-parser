import os
import io
import json
import base64
import time
import yaml
import fitz
from collections import defaultdict
from openai import OpenAI
from google.oauth2 import service_account
from googleapiclient.discovery import build
from googleapiclient.http import MediaIoBaseDownload
from docx import Document
