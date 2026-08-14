from sentence_transformers import SentenceTransformer


model = SentenceTransformer(
    "BAAI/bge-small-zh"
)


text="员工试用期为六个月"


vector=model.encode(text)


print(vector)

print(len(vector))