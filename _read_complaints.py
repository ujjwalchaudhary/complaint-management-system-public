import win32com.client

outlook = win32com.client.GetActiveObject("Outlook.Application")
ns = outlook.GetNamespace("MAPI")
sent = ns.GetDefaultFolder(5)
items = sent.Items
items.Sort("[SentOn]", True)

print("=== LATEST 10 DISPATCHED COMPLAINTS ===\n")
count = 0
i = 1
while count < 10 and i <= items.Count:
    item = items.Item(i)
    subj = str(item.Subject or "")
    i += 1
    if any(k in subj for k in ["-CMS", "-CAMC", "-AMC", "-RENTAL", "-SERVICE", "-INS", "-MIS"]):
        count += 1
        body = str(item.Body or "")
        lines = [l.strip() for l in body.split("\n") if l.strip()]

        # Find complaint number line
        comp_no = ""
        for l in lines:
            if "complaint no" in l.lower() and "–" in l:
                comp_no = l.split("–")[-1].strip() if "–" in l else l.split(":")[-1].strip()
                break

        # Find table row (after "Complaint No" header)
        table_data = {}
        for idx, l in enumerate(lines):
            if "complaint no" in l.lower() and "branch" in l.lower():
                # Next line is the data row
                if idx + 1 < len(lines):
                    data = lines[idx + 1].split("\t")
                    if len(data) >= 10:
                        table_data = {
                            "comp_no": data[0],
                            "branch": data[1],
                            "sol": data[2],
                            "state": data[3],
                            "city": data[4],
                            "fault": data[8] if len(data) > 8 else "",
                            "tentative": data[9] if len(data) > 9 else "",
                        }
                break

        print(f"--- {count}. {comp_no or subj[:60]} ---")
        print(f"    To: {item.To}")
        print(f"    Sent: {item.SentOn}")
        if table_data:
            for k, v in table_data.items():
                print(f"    {k}: {v}")
        print()
