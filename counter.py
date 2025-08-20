import csv
import os
import urllib.parse
from collections import Counter

def count_file_extensions(file_path):
    """
    Reads a TSV file and counts the occurrences of each file extension
    from the URLs in the second column.

    Args:
        file_path (str): The path to the TSV file.

    Returns:
        Counter: A dictionary-like object with file extensions as keys
                 and their counts as values.
    """
    # Use Counter for a more efficient and cleaner way to count items
    extension_count = Counter()

    # The 'encoding' parameter is good practice for text files
    with open(file_path, 'r', encoding='utf-8') as file:
        # csv.reader is excellent for handling delimited files like TSV
        reader = csv.reader(file, delimiter='\t')
        
        for row in reader:
            # Ensure the row has at least two columns
            if len(row) > 1:
                url_string = row[1].strip()
                
                # Step 1: Parse the URL to get the path, which correctly ignores
                # query parameters and fragments.
                parsed_url = urllib.parse.urlparse(url_string)
                url_path = parsed_url.path
                
                # Step 2: Use os.path.splitext to safely get the extension.
                # This handles cases with no extension or complex paths.
                # The result is a tuple (root, ext) like ('file', '.txt').
                # We want the extension part, and we make it lowercase
                # for consistent counting (e.g., '.JPG' and '.jpg' are the same).
                _, extension = os.path.splitext(url_path)
                
                # Remove the leading dot and make sure it's not an empty string
                extension = extension.lstrip('.').lower()

                # Only count valid extensions (e.g., ignore URLs with no extension like http://example.com)
                if extension:
                    extension_count[extension] += 1
    
    return extension_count

# Example usage
if __name__ == "__main__":
    file_path = 'doc_urls.tsv'  # Replace with your actual file path
    
    # Check if the file exists before trying to open it
    if not os.path.exists(file_path):
        print(f"Error: The file '{file_path}' was not found.")
    else:
        counts = count_file_extensions(file_path)
        
        # Print the results in a readable format
        if counts:
            print("File Extension Counts:")
            for ext, count in counts.items():
                print(f"{ext}: {count}")
        else:
            print("No file extensions were found in the specified file.")

