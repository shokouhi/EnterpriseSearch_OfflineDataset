#pdf: 5540643
#xls: 198306
#doc: 48911
#ppt: 4407

# for my input file doc_urls.tsv, I want to go thorough the file and only keep rows for which the 2nd column has one of the extensions listed above
# please note that 2nd column is a URL, so the extension is the part after the last dot in the path of the URL and anything after ? should be ignored
# Given that we have too many pdfs and excel files, I want to subsample and only keep 0.05% of PDFs and 5% of XLS files, while keeping all other extensions

    
import csv
import os
import urllib.parse
import random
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
    extension_count = Counter()
    with open(file_path, 'r', encoding='utf-8') as file:
        reader = csv.reader(file, delimiter='\t')
        for row in reader:
            if len(row) > 1:
                url_string = row[1].strip()
                parsed_url = urllib.parse.urlparse(url_string)
                url_path = parsed_url.path
                _, extension = os.path.splitext(url_path)
                extension = extension.lstrip('.').lower()
                if extension:
                    extension_count[extension] += 1
    return extension_count

def subsample_file(input_path, output_path, target_extensions, subsample_rates):
    """
    Goes through a TSV file, filters for specific extensions, and applies
    subsampling rates to certain file types.

    Args:
        input_path (str): The path to the input TSV file.
        output_path (str): The path where the new TSV file will be saved.
        target_extensions (set): A set of file extensions to keep.
        subsample_rates (dict): A dictionary mapping extensions to their
                                subsampling rate (e.g., {'pdf': 0.0005}).
                                Extensions not in this dictionary will be kept at 100%.
    """
    kept_count = 0
    with open(input_path, 'r', encoding='utf-8') as infile, \
         open(output_path, 'w', encoding='utf-8', newline='') as outfile:
        
        reader = csv.reader(infile, delimiter='\t')
        writer = csv.writer(outfile, delimiter='\t')
        
        for row in reader:
            if len(row) > 1:
                url_string = row[1].strip()
                parsed_url = urllib.parse.urlparse(url_string)
                url_path = parsed_url.path
                _, extension = os.path.splitext(url_path)
                extension = extension.lstrip('.').lower()

                # Check if the extension is one of our targets
                if extension in target_extensions:
                    
                    # Get the subsample rate, defaulting to 1.0 (100%) if not specified
                    rate = subsample_rates.get(extension, 1.0)
                    
                    # Apply subsampling
                    if random.random() <= rate:
                        writer.writerow(row)
                        kept_count += 1
    
    print(f"Successfully processed the file. Kept {kept_count} rows.")
    print(f"The subsampled data has been saved to '{output_path}'.")

# Example usage
if __name__ == "__main__":
    file_path = 'doc_urls.tsv'  # Replace with your actual input file path
    output_file_path = 'subsampled_docs.tsv'
    
    # Define the extensions we want to keep
    target_extensions = {'pdf', 'xls', 'doc', 'ppt'}
    
    # Define the subsampling rates for specific extensions
    subsample_rates = {
        'pdf': 0.0005, # Keep 0.05% of PDFs
        'xls': 0.05    # Keep 5% of XLS files
    }

    # Check if the input file exists before running the script
    if not os.path.exists(file_path):
        print(f"Error: The input file '{file_path}' was not found.")
    else:
        # Run the subsampling function
        subsample_file(file_path, output_file_path, target_extensions, subsample_rates)


