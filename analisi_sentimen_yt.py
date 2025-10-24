import json
import re
import csv
from openpyxl import load_workbook

def load_sentiment_dictionary(inset_dir):
    """Load sentiment dictionary from InSet Excel files and mapping file."""
    pos_words = {}
    neg_words = {}
    slang_dict = {}

    # Load positive words from kamus_positive.xlsx with weights
    wb_pos = load_workbook(f'{inset_dir}/kamus_positive.xlsx')
    sheet_pos = wb_pos.active
    for row in sheet_pos.iter_rows(min_row=2, values_only=True):
        if row[0] and len(row) >= 2:
            word = str(row[0]).lower()
            weight = float(row[1]) if row[1] is not None else 1
            pos_words[word] = weight

    # Load negative words from kamus_negative.xlsx with weights
    wb_neg = load_workbook(f'{inset_dir}/kamus_negative.xlsx')
    sheet_neg = wb_neg.active
    for row in sheet_neg.iter_rows(min_row=2, values_only=True):
        if row[0] and len(row) >= 2:
            word = str(row[0]).lower()
            weight = abs(float(row[1])) if row[1] is not None else 1  # Use absolute value
            neg_words[word] = -weight  # Make negative scores negative

    # Load slang to formal mapping from kamuskatabaku.xlsx
    wb_slang = load_workbook(f'{inset_dir}/kamuskatabaku.xlsx')
    sheet_slang = wb_slang.active
    for row in sheet_slang.iter_rows(min_row=2, values_only=True):
        if len(row) >= 2 and row[0] and row[1]:
            slang_dict[str(row[0]).lower()] = str(row[1]).lower()

    return pos_words, neg_words, slang_dict

def preprocess_text(text):
    """Preprocess text by lowercasing and removing punctuation."""
    # Remove punctuation and lowercase
    text = re.sub(r'[^\w\s]', '', text.lower())
    # Tokenize by splitting on spaces
    tokens = text.split()
    return tokens

def analyze_sentiment(tokens, pos_words, neg_words, slang_dict):
    """Analyze sentiment by calculating weighted scores, using slang mapping."""
    # Convert tokens using slang dictionary
    normalized_tokens = []
    for token in tokens:
        normalized_token = slang_dict.get(token, token)  # Map slang to formal if exists, else keep original
        normalized_tokens.append(normalized_token)

    positive_score = 0.0
    negative_score = 0.0
    positive_matches = []
    negative_matches = []

    for token in normalized_tokens:
        if token in pos_words:
            positive_score += pos_words[token]
            positive_matches.append(f"{token}({pos_words[token]})")
        if token in neg_words:
            negative_score += neg_words[token]  # tetap negatif untuk perhitungan
            negative_matches.append(f"{token}({abs(neg_words[token])})")

    # For classification: use weighted scores
    if positive_score > abs(negative_score):
        return "positive", positive_score, abs(negative_score), positive_matches, negative_matches
    elif abs(negative_score) > positive_score:
        return "negative", positive_score, abs(negative_score), positive_matches, negative_matches
    else:
        return "neutral", positive_score, abs(negative_score), positive_matches, negative_matches

def main(input_file, inset_dir):
    # Load sentiment dictionary from InSet
    pos_words, neg_words, slang_dict = load_sentiment_dictionary(inset_dir)

    # Load comments from JSON file
    with open(input_file, 'r', encoding='utf-8') as f:
        data = json.load(f)

    results = []

    for item in data:
        video_title = item['video_title']
        for comment in item['comments']:
            text = comment['comment']
            tokens = preprocess_text(text)
            sentiment, pos_score, neg_score, pos_matches_weighted, neg_matches_weighted = analyze_sentiment(tokens, pos_words, neg_words, slang_dict)

            pos_matched = [token for token in tokens if token in pos_words]
            neg_matched = [token for token in tokens if token in neg_words]

            # Calculate points (number of matched words) - legacy
            positive_points = len(pos_matched)
            negative_points = len(neg_matched)

            result = {
                "video_title": video_title,
                "comment": text,
                "tokens": tokens,
                "sentiment": sentiment,
                "positive_words": pos_matches_weighted,
                "negative_words": neg_matches_weighted,
                "positive_score": pos_score,
                "negative_score": neg_score,
                "positive_points": positive_points,  # legacy count
                "negative_points": negative_points   # legacy count
            }
            results.append(result)

    # Save results to JSON
    with open('yt_sentiment_analysis_result.json', 'w', encoding='utf-8') as f:
        json.dump(results, f, ensure_ascii=False, indent=4)

    # Save results to CSV including weighted scores
    csv_filename = 'yt_sentiment_analysis_result.csv'
    fieldnames = ['video_title', 'comment', 'tokens', 'sentiment', 'positive_score', 'negative_score', 'positive_words', 'negative_words', 'positive_points', 'negative_points']

    with open(csv_filename, 'w', newline='', encoding='utf-8') as csvfile:
        writer = csv.DictWriter(csvfile, fieldnames=fieldnames)
        writer.writeheader()
        for result in results:
            row = {
                'video_title': result['video_title'],
                'comment': result['comment'],
                'tokens': ';'.join(result['tokens']),
                'sentiment': result['sentiment'],
                'positive_score': result['positive_score'],
                'negative_score': result['negative_score'],
                'positive_words': ';'.join(result['positive_words']),
                'negative_words': ';'.join(result['negative_words']),
                'positive_points': result['positive_points'],  # legacy count
                'negative_points': result['negative_points']   # legacy count
            }
            writer.writerow(row)

    # Calculate totals
    total_comments = len(results)
    total_positive = sum(1 for r in results if r['sentiment'] == 'positive')
    total_negative = sum(1 for r in results if r['sentiment'] == 'negative')
    total_neutral = sum(1 for r in results if r['sentiment'] == 'neutral')

    # Calculate average points per comment
    avg_positive_points = sum(r['positive_points'] for r in results) / total_comments if total_comments > 0 else 0
    avg_negative_points = sum(r['negative_points'] for r in results) / total_comments if total_comments > 0 else 0

    print("Sentiment analysis complete using InSet lexicon with point calculations. Results saved to 'yt_sentiment_analysis_result.json' and 'yt_sentiment_analysis_result.csv'")
    print("\nSummary:")
    print(f"Total comments analyzed: {total_comments}")
    print(f"Positive comments: {total_positive}")
    print(f"Negative comments: {total_negative}")
    print(f"Neutral comments: {total_neutral}")
    print(f"Average positive points per comment: {avg_positive_points:.2f}")
    print(f"Average negative points per comment: {avg_negative_points:.2f}")

if __name__ == "__main__":
    input_json = "youtube_comments.json"
    inset_directory = "InSet"
    main(input_json, inset_directory)
