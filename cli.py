import click
import sys
import json
from core.citation_manager import WordCitationManager

@click.group()
def cli():
    """Word Citation Manager CLI
    
    A tool to natively add bibliography sources and insert citations into Microsoft Word.
    """
    pass

@cli.command()
@click.option('--tag', required=True, help='Unique identifier for the citation (e.g., Doe2024)')
@click.option('--title', required=True, help='Title of the work')
@click.option('--author', required=True, help='Author name (e.g., "John Doe")')
@click.option('--year', required=True, help='Publication year')
@click.option('--type', 'source_type', default='Book', help='Type of source (e.g., Book, ArticleInAPeriodical)')
def add_source(tag, title, author, year, source_type):
    """Add a new citation source to the Word Bibliography."""
    click.echo("Connecting to Microsoft Word...")
    try:
        manager = WordCitationManager()
        manager.add_source(tag, title, author, year, source_type)
        click.secho(f"Success: Added source '{tag}' to the document.", fg="green")
    except Exception as e:
        click.secho(f"Error: {e}", fg="red")
        sys.exit(1)

@cli.command()
@click.option('--tag', required=True, help='Unique identifier for the citation to insert')
def insert_citation(tag):
    """Insert an in-text citation field at the current cursor position."""
    click.echo("Connecting to Microsoft Word...")
    try:
        manager = WordCitationManager()
        manager.insert_citation(tag)
        click.secho(f"Success: Inserted citation '{tag}' into the document.", fg="green")
    except Exception as e:
        click.secho(f"Error: {e}", fg="red")
        sys.exit(1)

@cli.command()
@click.option('--file', 'json_file', required=True, type=click.Path(exists=True), help='Path to the JSON file containing citations.')
def bulk_process(json_file):
    """Bulk import sources and automatically replace text with citations."""
    click.echo(f"Reading citations from {json_file}...")
    try:
        with open(json_file, 'r', encoding='utf-8') as f:
            citations = json.load(f)
            
        manager = WordCitationManager()
        
        for cit in citations:
            tag = cit.get('tag')
            title = cit.get('title', 'Unknown Title')
            author = cit.get('author', 'Unknown Author')
            year = cit.get('year', '')
            source_type = cit.get('type', 'Book')
            replace_text = cit.get('replace_text')
            
            if not tag:
                click.secho("Skipping citation missing 'tag'.", fg="yellow")
                continue
                
            # 1. Add Source
            click.echo(f"Processing source: {tag}...")
            manager.add_source(tag, title, author, year, source_type)
            
            # 2. Find and Replace
            if replace_text:
                count = manager.replace_text_with_citation(replace_text, tag)
                if count > 0:
                    click.secho(f"  -> Replaced {count} occurrences of '{replace_text}' with field.", fg="green")
                else:
                    click.secho(f"  -> Text '{replace_text}' not found in document.", fg="yellow")
                    
        click.secho("Bulk processing complete!", fg="green", bold=True)
    except Exception as e:
        click.secho(f"Error: {e}", fg="red")
        sys.exit(1)

if __name__ == '__main__':
    cli()
