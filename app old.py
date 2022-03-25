from cmath import nan
import numpy as np
import pandas as pd
import re
from glob import glob
import os  # For File Manipulations like get paths, rename
from flask import Flask, flash, request, redirect, render_template, url_for, send_from_directory
from werkzeug.utils import secure_filename
import datetime
from vaderSentiment.vaderSentiment import SentimentIntensityAnalyzer
import pymongo

app = Flask(__name__)
app.secret_key = "secret key"  # for encrypting the session
#It will allow below 16MB contents only, you can change it
app.config['MAX_CONTENT_LENGTH'] = 16 * 1024 * 1024
path = os.getcwd()
# file Upload
UPLOAD_FOLDER = os.path.join(path, 'uploads')
# Make directory if "uploads" folder not exists
if not os.path.isdir(UPLOAD_FOLDER):
    os.mkdir(UPLOAD_FOLDER)
app.config['UPLOAD_FOLDER'] = UPLOAD_FOLDER
DOWNLOAD_FOLDER = os.path.join(path, 'downloads')
# Make directory if "uploads" folder not exists
if not os.path.isdir(DOWNLOAD_FOLDER):
    os.mkdir(DOWNLOAD_FOLDER)
app.config['DOWNLOAD_FOLDER'] = DOWNLOAD_FOLDER
ALLOWED_EXTENSIONS = set(['xlsx', 'xls'])
client = pymongo.MongoClient(
    "mongodb+srv://admin:admin@pd-cluster0.z4c1g.mongodb.net/myFirstDatabase?retryWrites=true&w=majority"
)
db = client['Medlife']
collection = db['Candidates']


def allowed_file(filename):
    return '.' in filename and filename.rsplit(
        '.', 1)[1].lower() in ALLOWED_EXTENSIONS


def sentiment_scores(sentence):

    print(sentence)
    if pd.isnull(sentence):
        # print("Here")
        return 0

    # Create a SentimentIntensityAnalyzer object.
    sid_obj = SentimentIntensityAnalyzer()

    # polarity_scores method of SentimentIntensityAnalyzer
    # object gives a sentiment dictionary.
    # which contains pos, neg, neu, and compound scores.
    sentiment_dict = sid_obj.polarity_scores(sentence)

    # print("Overall sentiment dictionary is : ", sentiment_dict)
    # print("sentence was rated as ", sentiment_dict['neg'] * 100, "% Negative")
    # print("sentence was rated as ", sentiment_dict['neu'] * 100, "% Neutral")
    # print("sentence was rated as ", sentiment_dict['pos'] * 100, "% Positive")

    # print("Sentence Overall Rated As", end=" ")

    # decide sentiment as positive, negative and neutral
    if sentiment_dict['compound'] >= 0.05:
        # print("Positive")
        return 1

    elif sentiment_dict['compound'] <= -0.05:
        # print("Negative")
        return -1

    else:
        # print("Neutral")
        return 0


def excel_processing_step1(path, folder_name, checked=True):
    files = glob(path + '\*.xlsx')
    files.extend(glob(path + '\*.xls'))
    result=pd.DataFrame()
    for file in files:
        df = pd.read_excel(file, dtype=str)
        if "Selected?" in df.columns:
            updates = []
            for row in df.iterrows():
                # print(row)
                record = row[1].to_dict()
                updates.append(
                    collection.update_one(
                        {
                            'Name': record.get('Name'),
                            'Contact': record.get('Contact')
                        }, {
                            '$set': {
                                'Selected?':
                                record.get('Selected?'),
                                'Detailed Interview Feedback':
                                record.get('Detailed Interview Feedback')
                            }
                        },
                        upsert=True))

            try:
                collection.bulk_write(updates)
            except:
                pass
            result=df

    # for file in files:
    #     df = pd.read_excel(file, dtype=str)
        else:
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

            Location = df.filter(regex=re.compile(
                '^(([Current]+|[Present]+){2,}?(\s|\.)?\s?)?([Location]{3,}\.?|\.)$',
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

            Interviewed = df.filter(regex=re.compile(
                'Interested to attend TCS interview?', re.IGNORECASE))
            if Interviewed.empty:
                Interviewed = pd.DataFrame(
                    columns=['Interested to attend TCS interview?'],
                    index=range(len(df)))

            # Skills = pd.DataFrame(columns=['Ready For Interview?'], index=range(len(df)))
            temp = pd.DataFrame().assign(Name=Name,
                                        Vendor=Vendor,
                                        Contact=Contact,
                                        Location=Location,
                                        Experience=Experience,
                                        Skills=Skills,
                                        Notice_Period=Notice,
                                        Interviewed=Interviewed)
            frames.append(temp)

            result = pd.concat(frames, ignore_index=True)

            result.drop_duplicates(subset=['Name', 'Contact'], inplace=True)

            collection.insert_many(result.to_dict('records'))
            result['Ready For Interview?'] = ''
            if checked == True:
                result = result[result['Interviewed'].str.match(
                    'Ready For Interview|No response|Not reachable',
                    case=True,
                    na=True)]
            else:
                result = result[result['Interviewed'].str.match('Ready For Interview',
                                                                case=True,
                                                                na=False)]
            del result['Interviewed']

    os.mkdir(os.path.join(app.config['DOWNLOAD_FOLDER'], "Step1", folder_name))

    # result.to_excel(app.config['DOWNLOAD_FOLDER'] + '/Step1/' + folder_name +
    #                 '/Output.xlsx',
    #                 index=False)

    writer = pd.ExcelWriter(app.config['DOWNLOAD_FOLDER'] + '/Step1/' +
                            folder_name + '/Output_Step1.xlsx')
    result.to_excel(writer, index=False)

    for column in result:
        column_length = max(result[column].astype(str).map(len).max(),
                            len(column))
        column_length = min(column_length, 50)
        col_idx = result.columns.get_loc(column)
        writer.sheets['Sheet1'].set_column(col_idx, col_idx, column_length)

    writer.save()


def excel_processing_step2(path, folder_name):
    files = glob(path + '\*.xlsx')
    files.extend(glob(path + '\*.xls'))

    frames = []
    for file in files:
        df = pd.read_excel(file, dtype=str)
        frames.append(df)

    result = pd.concat(frames, ignore_index=True)
    result.drop_duplicates(subset=['Name', 'Contact'], inplace=True)

    collection.update_many({}, {"$set": {"Ready For Interview?": "No"}})

    updates = []

    for row in df.iterrows():
        # print(row)
        record = row[1].to_dict()
        updates.append(
            collection.update_one(
                {
                    'Name': record.get('Name'),
                    'Contact': record.get('Contact')
                }, {
                    '$set': {
                        'Ready For Interview?':
                        record.get('Ready For Interview?')
                    }
                },
                upsert=True))

    try:
        collection.bulk_write(updates)
    except:
        pass
    # for row in result.iterrows():
    #     record = row[1].to_dict()
    #     result = collection.replace_one(
    #         {
    #             'Name': record.get('Name'),
    #             'Contact': record.get('Contact')
    #         },
    #         record,
    #         upsert=True)


    result = result[result['Ready For Interview?'].str.match('Y.*',
                                                             case=False,
                                                             na=False)]
    del result['Ready For Interview?']
    result['Selected?'] = ''
    result['Detailed Interview Feedback'] = ''

    os.mkdir(os.path.join(app.config['DOWNLOAD_FOLDER'], "Step2", folder_name))

    writer = pd.ExcelWriter(app.config['DOWNLOAD_FOLDER'] + '/Step2/' +
                            folder_name + '/Output_Step2.xlsx')
    result.to_excel(writer, index=False)

    for column in result:
        column_length = max(result[column].astype(str).map(len).max(),
                            len(column))
        column_length = min(column_length, 50)
        col_idx = result.columns.get_loc(column)
        writer.sheets['Sheet1'].set_column(col_idx, col_idx, column_length)

    writer.save()


def excel_processing_step3(path, folder_name):
    files = glob(path + '\*.xlsx')
    files.extend(glob(path + '\*.xls'))

    frames = []
    for file in files:
        df = pd.read_excel(file, dtype=str)
        frames.append(df)

    result = pd.concat(frames, ignore_index=True)
    result.drop_duplicates(subset=['Name', 'Contact'], inplace=True)

    result['Suggestion'] = result['Detailed Interview Feedback'].apply(
        sentiment_scores)

    os.mkdir(os.path.join(app.config['DOWNLOAD_FOLDER'], "Step3", folder_name))

    writer = pd.ExcelWriter(app.config['DOWNLOAD_FOLDER'] + '/Step3/' +
                            folder_name + '/Output_Step3.xlsx')
    result.to_excel(writer, index=False)

    for column in result:
        column_length = max(result[column].astype(str).map(len).max(),
                            len(column))
        column_length = min(column_length, 50)
        col_idx = result.columns.get_loc(column)
        writer.sheets['Sheet1'].set_column(col_idx, col_idx, column_length)

    writer.save()


@app.route('/')
def upload_form():
    return render_template('index.html')


# @app.route("/")
# def hello_world():
#     return "<p>Hello, World!</p>"


@app.route('/upload1', methods=['POST'])
def upload_file1():
    if request.method == 'POST':

        if 'files[]' not in request.files:
            # flash('No file part')
            return redirect(request.url)

        is_checked = request.form.get('checked')

        files = request.files.getlist('files[]')
        folder_name = datetime.datetime.now().strftime("%y%m%d_%H%M%S")
        os.mkdir(
            os.path.join(app.config['UPLOAD_FOLDER'], "Step1", folder_name))
        for file in files:
            if file and allowed_file(file.filename):
                filename = secure_filename(file.filename)
                file.save(
                    os.path.join(app.config['UPLOAD_FOLDER'], "Step1",
                                 folder_name, filename))
        # flash('File(s) successfully uploaded')

        excel_processing_step1(
            os.path.join(app.config['UPLOAD_FOLDER'], "Step1", folder_name),
            folder_name, bool(is_checked))
        # return redirect('/')
        return send_from_directory(app.config['DOWNLOAD_FOLDER'] + '/Step1/' +
                                   folder_name,
                                   filename='Output_Step1.xlsx',
                                   as_attachment=True)
        # return redirect(url_for('upload_form',value=value))
        # return render_template('index.html', value=value)


@app.route('/upload2', methods=['POST'])
def upload_file2():
    if request.method == 'POST':

        if 'files[]' not in request.files:
            # flash('No file part')
            return redirect(request.url)

        files = request.files.getlist('files[]')
        folder_name = datetime.datetime.now().strftime("%y%m%d_%H%M%S")
        os.mkdir(
            os.path.join(app.config['UPLOAD_FOLDER'], "Step2", folder_name))
        for file in files:
            if file and allowed_file(file.filename):
                filename = secure_filename(file.filename)
                file.save(
                    os.path.join(app.config['UPLOAD_FOLDER'], "Step2",
                                 folder_name, filename))

        # flash('File(s) successfully uploaded')
        excel_processing_step2(
            os.path.join(app.config['UPLOAD_FOLDER'], "Step2", folder_name),
            folder_name)
        return send_from_directory(app.config['DOWNLOAD_FOLDER'] + '/Step2/' +
                                   folder_name,
                                   filename='Output_Step2.xlsx',
                                   as_attachment=True)


@app.route('/upload3', methods=['POST'])
def upload_file3():
    if request.method == 'POST':

        if 'files[]' not in request.files:
            # flash('No file part')
            return redirect(request.url)

        files = request.files.getlist('files[]')
        folder_name = datetime.datetime.now().strftime("%y%m%d_%H%M%S")
        os.mkdir(
            os.path.join(app.config['UPLOAD_FOLDER'], "Step3", folder_name))
        for file in files:
            if file and allowed_file(file.filename):
                filename = secure_filename(file.filename)
                file.save(
                    os.path.join(app.config['UPLOAD_FOLDER'], "Step3",
                                 folder_name, filename))

        # flash('File(s) successfully uploaded')
        excel_processing_step3(
            os.path.join(app.config['UPLOAD_FOLDER'], "Step3", folder_name),
            folder_name)
        return send_from_directory(app.config['DOWNLOAD_FOLDER'] + '/Step3/' +
                                   folder_name,
                                   filename='Output_Step3.xlsx',
                                   as_attachment=True)


if __name__ == "__main__":
    app.run(host='127.0.0.1', port=5000, debug=True, threaded=True)
