from cmath import nan
from datetime import datetime
import io
import os
import random
import re
from time import sleep
from tokenize import String
import json

import pandas as pd
import pymongo
from flask import (Flask, Response, flash, redirect, render_template, request,
                   send_file, send_from_directory, url_for)
from scipy import rand
from vaderSentiment.vaderSentiment import SentimentIntensityAnalyzer

buffer = io.BytesIO()
app = Flask(__name__)
app.secret_key = "secret key"
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024
path = os.getcwd()
# UPLOAD_FOLDER = os.path.join(path, 'uploads')
# if not os.path.isdir(UPLOAD_FOLDER):
#     os.mkdir(UPLOAD_FOLDER)
# app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
ASSET_FOLDER = os.path.join(path, 'asset')
# if not os.path.isdir(ASSET_FOLDER):
#     os.mkdir(ASSET_FOLDER)
app.config['ASSET_FOLDER'] = ASSET_FOLDER
ALLOWED_EXTENSIONS = set(['xlsx', 'xls'])
client = pymongo.MongoClient(
    "mongodb+srv://admin:admin@pd-cluster0.z4c1g.mongodb.net/myFirstDatabase?retryWrites=true&w=majority"
)
db = client['Medlife']
collection = db['Candidates']


@app.route('/downloadTemplate')
def getTemplate():
    return send_from_directory(app.config['ASSET_FOLDER'],
                               filename='Input_Template.xlsx',
                               as_attachment=True)


def allowed_file(filename):
    return '.' in filename and filename.rsplit(
        '.', 1)[1].lower() in ALLOWED_EXTENSIONS


def sentiment_scores(sentence):

    if pd.isnull(sentence):
        return 0

    sid_obj = SentimentIntensityAnalyzer()
    sentiment_dict = sid_obj.polarity_scores(sentence)

    # print("Overall sentiment dictionary is : ", sentiment_dict)
    # print("sentence was rated as ", sentiment_dict['neg'] * 100, "% Negative")
    # print("sentence was rated as ", sentiment_dict['neu'] * 100, "% Neutral")
    # print("sentence was rated as ", sentiment_dict['pos'] * 100, "% Positive")

    # print("Sentence Overall Rated As", end=" ")

    if sentiment_dict['compound'] >= 0.05:
        # print("Positive")
        return 1

    elif sentiment_dict['compound'] <= -0.05:
        # print("Negative")
        return -1

    else:
        # print("Neutral")
        return 0


def clean_response(value):
    if str(value) == 'nan':
        return nan
    if value.lower().strip() in ['yes', 'y', 'true', '1']:
        return "Yes"
    elif value.lower().strip() == 'not reachable':
        return 'Not Reachable'
    else:
        return "No"


def excel_processing_step1(files):
    result = pd.DataFrame()
    for file in files:
        df = pd.read_excel(file, dtype=str)

        frames = []

        Name = df.filter(regex=re.compile(
            '^(([Candidate]+|[Employee]+){3,}?(\s)?)?Name', re.IGNORECASE))
        if Name.empty:
            Name = pd.DataFrame(columns=['Name'], index=range(len(df)))

        Vendor = df.filter(regex=re.compile(
            '^(BA(|\scompany|\svendor)$)|(^(Recruiter|Vendor)\s+Name)|^(vendor)',
            re.IGNORECASE))
        if Vendor.empty:
            Vendor = pd.DataFrame(columns=['Vendor'], index=range(len(df)))

        Contact = df.filter(regex=re.compile(
            '^((Contact|Phone|ph)(\s|\.)?)?([Number]{3,}|no|\.)$',
            re.IGNORECASE))
        if Contact.empty:
            Contact = pd.DataFrame(columns=['Contact'], index=range(len(df)))

        Email = df.filter(regex=re.compile('.*email.*', re.IGNORECASE))
        if Email.empty:
            Email = pd.DataFrame(columns=['Email'], index=range(len(df)))

        Location = df.filter(regex=re.compile(
            '^(([Current]+|[Present]+){2,}?(\s|\.)?\s?)?(Location\.?|\.)$',
            re.IGNORECASE))
        if Location.empty:
            Location = pd.DataFrame(columns=['Location'], index=range(len(df)))

        Experience = df.filter(regex=re.compile(
            '^(([Total]+){2,}?(\s|\.)?\s?)?([Experience]{3,}\.?|\.)$',
            re.IGNORECASE))
        if Experience.empty:
            Experience = pd.DataFrame(columns=['Experience'],
                                      index=range(len(df)))

        Notice = df.filter(regex=re.compile(
            '^(Notice Period|Notice)|^(N(\.|\s|\.\s)?P(\.|\s)?)',
            re.IGNORECASE))
        if Notice.empty:
            Notice = pd.DataFrame(columns=['Notice'], index=range(len(df)))

        Skills = df.filter(
            regex=re.compile('^(Primary\s)?skill.*', re.IGNORECASE))
        if Skills.empty:
            Skills = pd.DataFrame(columns=['Skills'], index=range(len(df)))

        temp = pd.DataFrame().assign(Name=Name,
                                     Vendor=Vendor,
                                     Contact=Contact,
                                     Email=Email,
                                     Location=Location,
                                     Experience=Experience,
                                     Skills=Skills,
                                     Notice_Period=Notice)
        frames.append(temp)

    result = pd.concat(frames, ignore_index=True)

    result.drop_duplicates(subset=['Name', 'Contact'], inplace=True)

    updates = []

    for row in result.iterrows():
        record = row[1].to_dict()
        res = collection.find_one(
            {
                'Name': record.get('Name'),
                'Contact': record.get('Contact')
            }, {
                "_id": 1,
                "Selected?": 1
            })
        try:
            if res['Selected?'] == 'Yes':
                result.drop(row[0], inplace=True)
        except:
            collection.update_one(
                {
                    'Name': record.get('Name'),
                    'Contact': record.get('Contact')
                }, {
                    '$set': {
                        'Name': record.get('Name'),
                        'Vendor': record.get('Vendor'),
                        'Contact': record.get('Contact'),
                        'Location': record.get('Location'),
                        'Experience': record.get('Experience'),
                        'Skills': record.get('Skills'),
                        'Notice_Period': record.get('Notice_Period'),
                        'Date_Created': datetime.now()
                    }
                },
                upsert=True)

    # try:
    # temp=collection.bulk_write(updates)
    # print(temp)
    # except:
    # print(e)

    # collection.insert_many(result.to_dict('records'))
    result['Ready For Interview?'] = ''
    result['Selected?'] = ''
    result['Detailed Interview Feedback'] = ''
    result['Turn-Up Confidence'] = ''

    # os.mkdir(os.path.join(app.config['DOWNLOAD_FOLDER'], "Step1", folder_name))

    # buffer.flush()
    # buffer.seek(0)
    global buffer
    buffer = io.BytesIO()
    writer = pd.ExcelWriter(buffer)
    result.to_excel(writer, index=False)

    for column in result:
        column_length = max(result[column].astype(str).map(len).max(),
                            len(column))
        column_length = min(column_length, 50)
        col_idx = result.columns.get_loc(column)
        writer.sheets['Sheet1'].set_column(col_idx, col_idx, column_length)

    writer.save()
    return result


def excel_processing_step2(files):
    frames = []
    for file in files:
        df = pd.read_excel(file, dtype=str)
        frames.append(df)

    result = pd.concat(frames, ignore_index=True)
    result.drop_duplicates(subset=['Name', 'Contact'], inplace=True)

    collection.update_many({}, {"$set": {"Ready For Interview?": "No"}})

    result = result[result['Ready For Interview?'].str.match('Y.*',
                                                             case=False,
                                                             na=False)]
    result['Ready For Interview?'] = df['Ready For Interview?'].apply(
        clean_response)
    result['Selected?'] = ''
    result['Detailed Interview Feedback'] = ''

    updates = []

    for row in result.iterrows():
        record = row[1].to_dict()
        updates.append(
            collection.update_one(
                {
                    'Name': record.get('Name'),
                    'Contact': record.get('Contact')
                },
                {
                    '$set': {
                        'Ready For Interview?':
                        record.get('Ready For Interview?'),
                        # 'Selected?': '',
                        # 'Detailed Interview Feedback': ''
                    }
                },
                upsert=False))

    try:
        collection.bulk_write(updates)
    except:
        pass
    del result['Ready For Interview?']

    # os.mkdir(os.path.join(app.config['DOWNLOAD_FOLDER'], "Step2", folder_name))
    # buffer.flush()
    global buffer
    buffer = io.BytesIO()
    # buffer.seek(0)
    # writer = pd.ExcelWriter(buffer)
    # result.to_excel(writer, index=False)
    with pd.ExcelWriter(buffer, engine="xlsxwriter") as writer:
        result.to_excel(writer, sheet_name="Sheet1", index=False)

    for column in result:
        column_length = max(result[column].astype(str).map(len).max(),
                            len(column))
        column_length = min(column_length, 50)
        col_idx = result.columns.get_loc(column)
        writer.sheets['Sheet1'].set_column(col_idx, col_idx, column_length)

    writer.save()

    return result


def excel_processing_step3(files, checked):

    master = []
    for file in files:
        df = pd.read_excel(file, dtype=str)
        df['Selected?'] = df['Selected?'].apply(clean_response)
        df['Ready For Interview?'] = df['Ready For Interview?'].apply(
            clean_response)
        # print(df)
        temp = df.values
        for i, row in enumerate(temp):
            masterIndex = next((index for index, each in enumerate(master)
                                if each[0] == row[0] and each[2] == row[2]),
                               None)
            if masterIndex:
                if row[9] == 'Yes' and master[masterIndex][9] == 'No':
                    master[masterIndex][9] = 'Yes'
                    master[masterIndex][10] = row[10]
            else:
                master.append(row)

            # if row[9] == 'Yes':
            res = collection.find_one({
                'Name': row[0],
                'Contact': row[2]
            }, {
                "_id": 1,
                "Selected?": 1
            })
            # print(res['Selected?'], res['_id'])
            try:
                if res['Selected?'] != 'Yes':
                    collection.update_one({'_id': res['_id']}, {
                        '$set': {
                            'Ready For Interview?': row[8],
                            'Selected?': row[9],
                            'Detailed Interview Feedback': row[10]
                        }
                    })
            except:
                collection.update_one({'_id': res['_id']}, {
                    '$set': {
                        'Ready For Interview?': row[8],
                        'Selected?': row[9],
                        'Detailed Interview Feedback': row[10]
                    }
                })
    # print(master)
    masterdf = pd.DataFrame(master,
                            columns=[
                                'Name', 'Vendor', 'Contact', 'Email',
                                'Location', 'Experience', 'Skills',
                                'Notice_Period', 'Ready For Interview?',
                                'Selected?', 'Detailed Interview Feedback',
                                'Turn-Up Confidence'
                            ])
    result = masterdf
    result.drop_duplicates(subset=['Name', 'Contact'], inplace=True)

    result['Suggestion'] = result['Detailed Interview Feedback'].apply(
        sentiment_scores)
    result.drop(result[result['Ready For Interview?'] == 'No'].index,
                inplace=True)
    result.drop(result[result['Selected?'] == 'No'].index, inplace=True)
    if checked == False:
        result = result[result['Selected?'].str.match('Yes',
                                                      case=False,
                                                      na=False)]

    # os.mkdir(os.path.join(app.config['DOWNLOAD_FOLDER'], "Step3", folder_name))
    # buffer.flush()
    # buffer.seek(0)
    global buffer
    buffer = io.BytesIO()
    # print(buffer.getvalue())
    writer = pd.ExcelWriter(buffer)
    result.to_excel(writer, index=False)

    for column in result:
        column_length = max(result[column].astype(str).map(len).max(),
                            len(column))
        column_length = min(column_length, 50)
        col_idx = result.columns.get_loc(column)
        writer.sheets['Sheet1'].set_column(col_idx, col_idx, column_length)

    writer.save()
    return result


@app.route('/')
def upload_form():
    return render_template('test.html')


# @app.route("/")
# def hello_world():
#     return "<p>Hello, World!</p>"
@app.route('/download')
def download():
    idx = int(request.args.get('q'))
    fname = ['Output_Step1', 'Output_Step2', 'Output_Step3']
    headers = {
        'Content-Disposition': 'attachment; filename=' + fname[idx] + '.xlsx',
        'Content-type': 'application/vnd.ms-excel'
    }
    return Response(buffer.getvalue(),
                    mimetype='application/vnd.ms-excel',
                    headers=headers)
    # return send_file(
    #     buffer.getvalue(),
    #     mimetype=
    #     'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    #     attachment_filename=fname[idx]+".xlsx",
    #     as_attachment=True)


@app.route('/upload1', methods=['POST','GET'])
def upload_file1():
    if request.method == 'POST':

        if 'files[]' not in request.files:
            return redirect(request.url)

        files = request.files.getlist('files[]')

        df = excel_processing_step1(files)
        return render_template('test.html',d=0,scroll='tool')
        return render_template(
            'download.html',
            tables=[
                df.to_html(
                    classes=
                    'table table-hover table-responsive table-bordered border-dark',
                    index=None)
            ],
            q=0)

    # if request.method == 'GET':
    #     return render_template('test.html')

    # return Response(buffer.getvalue(),
    #                 mimetype='application/vnd.ms-excel',
    #                 headers=headers)


# @app.route('/upload2', methods=['POST'])
# def upload_file2():
#     if request.method == 'POST':

#         if 'files[]' not in request.files:
#             return redirect(request.url)

#         files = request.files.getlist('files[]')
#         df = excel_processing_step2(files)
#         # return render_template('test.html', d=1)
#         return render_template(
#             'download.html',
#             tables=[
#                 df.to_html(
#                     classes=
#                     'table table-hover table-responsive table-bordered border-dark',
#                     index=None)
#             ],
#             q=1)


@app.route('/upload3', methods=['POST'])
def upload_file3():
    if request.method == 'POST':

        if 'files[]' not in request.files:
            return redirect(request.url)

        is_checked = request.form.get('checked')
        files = request.files.getlist('files[]')
        df = excel_processing_step3(files, bool(is_checked))
        return render_template('test.html', d=2,scroll='tool')
        return render_template(
            'download.html',
            tables=[
                df.to_html(
                    classes=
                    'table table-hover table-responsive table-bordered border-dark',
                    index=None)
            ],
            q=2)
    if request.method == 'GET':
        return render_template('test.html')

@app.route('/api', methods=['GET'])
def api():
    if request.headers.get('accept') == 'text/event-stream':

        def randGen():
            while 1:
                value = str(random.randint(0, 50))
                yield "data: "+value+"\n\n"
                if value == 10:
                    break
                sleep(1)

        return Response(randGen(), content_type='text/event-stream')
    return redirect(url_for('upload_form'))



if __name__ == "__main__":
    app.run(host='0.0.0.0', port=5000, debug=True, threaded=True)
