from openai import OpenAI
from docx import Document
from pypdf import PdfReader
from openpyxl import load_workbook
from pptx import Presentation
from sentence_transformers import SentenceTransformer
import glob
import os
import faiss

try:
    from config import DEEPSEEK_API_KEY
except ImportError:
    DEEPSEEK_API_KEY = ""

if not DEEPSEEK_API_KEY:
    print("错误：未配置 API Key。")
    print("请将 config.example.py 复制为 config.py，并填入你的 DeepSeek API Key。")
    print("申请地址：https://platform.deepseek.com")
    exit(1)

client=OpenAI(api_key=DEEPSEEK_API_KEY,base_url="https://api.deepseek.com")
conversation_history=[]

def read_word(file):
    doc=Document(file)
    text=""
    for paragraph in doc.paragraphs:
        text+=paragraph.text+"\n"
    return text

def read_pdf(file):
    reader = PdfReader(file)
    text=""
    for page in reader.pages:
        result=page.extract_text()
        if result:
            text+=result+"\n"
    return text

def read_txt(file):
    print("正在读取TXT:", file)

    with open(file, "rb") as f:
        raw = f.read()

    print("文件前100字节:")
    print(raw[:100])

    return raw.decode("utf-8")

def read_excel(file):
    workbook=load_workbook(file)
    text=""
    for sheet in workbook.worksheets:
        text+=f"\n工作表：{sheet.title}\n"
        for row in sheet.iter_rows():
            row_text=[]
            for cell in row:
                if cell.value is not None:
                    row_text.append(str(cell.value))
                else:
                    row_text.append("")
            if row_text:
                text+="|".join(row_text)+"\n"
    return text

def read_ppt(file):
    prs=Presentation(file)
    text=""
    for slide_number,slide in enumerate(prs.slides):
        text+=f"\n第{slide_number+1}页:\n"
        for shape in slide.shapes:
            if hasattr(shape, "text"):
                text+=shape.text+"\n"
    return text

def read_file(file):
    filename = os.path.basename(file)
    suffix=file.lower()
    text = ""
    if suffix.endswith(".docx"):
        text = read_word(file)
    elif suffix.endswith(".pdf"):
        text = read_pdf(file)
    elif suffix.endswith(".txt"):
        text = read_txt(file)
    elif suffix.endswith(".xlsx"):
        text = read_excel(file)
    elif suffix.endswith(".pptx"):
        text = read_ppt(file)
    else:
        return ""
    return f"""
    [文件名]
    {filename}
    [正文]
    {text}
    """

def read_folder(folder):
    all_text=""
    for filename in os.listdir(folder):
        if filename.startswith("~$"):
            continue
        filepath=os.path.join(folder,filename)
        if os.path.isfile(filepath):
            print("正在读取：",filename)
            text=read_file(filepath)
            if text:
                all_text+="\n"
                all_text+=f"========文件开始========\n"
                all_text+=f"文件名:{filename}\n"
                all_text+=text
                all_text+=f"\n========文件结束========\n"
    return all_text

def load_document(path):
    path=path.strip('"')
    if not os.path.exists(path):
        print("路径不存在")
        exit()
    if os.path.isdir(path):
        print("检测到文件夹")
        return read_folder(path)
    else:
        print("检测到单文件")
        return read_file(path)

def split_text(text):
    size=800
    overlap=200
    chunks=[]
    current_filename=""
    lines=text.split("\n")
    current_text=""
    for line in lines:
        if line.startswith("文件名:"):
            current_filename=line
        current_text+=line+"\n"
        if len(current_text)>=size:
            chunk=current_filename+"\n"+current_text
            chunks.append(chunk)
            current_text=current_filename+"\n"
    if current_text:
        chunks.append(current_filename+"\n"+current_text)
    return chunks

def create_vector_database(chunks,vectors):
    dimension=len(vectors[0])
    index=faiss.IndexFlatIP(dimension)
    index.add(vectors)
    return index

def search_vector(question,embedding_model,index,chunks):
    question_vector=embedding_model.encode([question],normalize_embeddings=True)
    distance,ids=index.search(question_vector,8)
    contex=""
    for i in ids[0]:
        if i < 0:
            continue
        print("\n=====检索到片段=====")
        print(chunks[i][:200])
        contex+=chunks[i]+"\n"
    return contex

def ask_deepseek(question, context):
    global conversation_history
    messages = [{"role": "system", "content":
        """
        你是一个企业内部文档问答助手。
        你的任务是根据用户提供的文档内容回答问题。
        回答规则：
        1. 只能使用提供的文档内容作为依据，不允许使用外部知识补充。
        2. 如果文档中存在明确答案，请准确提取并整理回答。
        3. 如果用户的问题涉及文档中没有的信息，请明确回答：“未找到相关信息。”
        4. 不允许进行推测、预测、假设或主观评价。
        5. 不要编造文档中不存在的人名、数据、时间、事件或结论。
        6. 回答时优先保持文档原有的事实、术语和含义，不要随意改变原文意思。
        7. 如果问题涉及多个文档内容，请综合已有文档信息回答。
        8. 如果文档信息不足以回答问题，请说明缺少哪些信息，而不是自行补充。
        9. 请结合对话历史理解用户问题（如“它”“上面说的”等指代），保持上下文连贯。
        10. 如果回答需要多个文档片段，请先综合所有检索到的信息。
        11. 如果检索结果没有包含答案，不允许根据常识补充。
        12. 对数字、排名、数量问题，必须引用完整数据来源，不得根据部分数据推断。
        请始终以准确、客观、基于文档为原则回答。
        """}]
    messages.append({"role": "user", "content": f"以下是回答所依据的文档内容：\n{context}"})
    messages.extend(conversation_history[-20:])
    messages.append({"role": "user", "content": question})
    response = client.chat.completions.create(model="deepseek-chat",messages=messages)
    answer = response.choices[0].message.content
    conversation_history.append({"role": "user", "content": question})
    conversation_history.append({"role": "assistant", "content": answer})
    return answer

def load_embedding_model():
    try:
        return SentenceTransformer("BAAI/bge-small-zh")
    except Exception:
        snapshots = glob.glob(os.path.expanduser(
            r"~/.cache/huggingface/hub/models--BAAI--bge-small-zh/snapshots/*/"))
        if snapshots:
            return SentenceTransformer(sorted(snapshots)[-1])
        print("嵌入模型加载失败：请确认网络正常（首次运行需自动下载模型）。")
        raise

if __name__ == "__main__":
    print("AI文档小助手")
    path=input("\n请输入文件或文件夹路径：")
    document_text=load_document(path)
    print("\n文档读取完成")
    chunks=split_text(document_text)
    embedding_model=load_embedding_model()
    vectors = embedding_model.encode(chunks,normalize_embeddings=True)
    index=create_vector_database(chunks, vectors)
    while True:
        question = input("\n请输入问题：")
        if question == "退出":break
        if question == "清空对话":
            conversation_history.clear()
            print("对话历史已清空")
            continue
        context=search_vector(question,embedding_model,index,chunks)
        answer=ask_deepseek(question,context)
        print(answer)