import chromadb

DB_PATH = "/Users/ramandeepsingh/Documents/AI Project/chroma_db"

print("\nConnecting to:", DB_PATH)

client = chromadb.PersistentClient(path=DB_PATH)

collections = client.list_collections()

print("\nCollections found:", len(collections))

for c in collections:
    print("\nCollection name:", c.name)

    col = client.get_collection(c.name)

    print("Count:", col.count())

    print("\nPeek into collection:")
    print(col.peek())

    print("\nSample query test:")

    try:
        result = col.query(
            query_texts=["test"],
            n_results=3
        )
        print(result)
    except Exception as e:
        print("Query failed:", e)
