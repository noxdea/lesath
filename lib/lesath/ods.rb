# frozen_string_literal: true

module Lesath
  module ODS
    OFFICE = "urn:oasis:names:tc:opendocument:xmlns:office:1.0"
    TABLE = "urn:oasis:names:tc:opendocument:xmlns:table:1.0"
    TEXT = "urn:oasis:names:tc:opendocument:xmlns:text:1.0"
    OF = "urn:oasis:names:tc:opendocument:xmlns:of:1.2"
    MANIFEST = "urn:oasis:names:tc:opendocument:xmlns:manifest:1.0"
    MIME = "application/vnd.oasis.opendocument.spreadsheet"
    module_function

    def read(path)
      parts = Package.read(path)
      raise UnsupportedFeature, "unsupported ODS package parts" unless parts.keys.sort == ["META-INF/manifest.xml", "content.xml", "mimetype"].sort
      raise InvalidPackage, "not an ODS spreadsheet" unless parts["mimetype"] == MIME
      check_manifest(parts.fetch("META-INF/manifest.xml"))
      root = Package.xml(parts.fetch("content.xml"))
      Package.check(root, OFFICE, "document-content", attributes: [[OFFICE, "version"]], children: [[OFFICE, "body"]])
      raise UnsupportedFeature, "unsupported ODS version" unless root[OFFICE, "version"] == "1.3"
      body = root.elements
      raise InvalidPackage, "missing ODS body" unless body.length == 1
      Package.check(body.first, OFFICE, "body", children: [[OFFICE, "spreadsheet"]])
      spreadsheet = body.first.elements
      raise InvalidPackage, "missing ODS spreadsheet" unless spreadsheet.length == 1
      Package.check(spreadsheet.first, OFFICE, "spreadsheet", children: [[TABLE, "table"]])
      book = Workbook.new(source_format: :ods)
      spreadsheet.first.elements.each { |table| parse_table(table, book) }
      raise InvalidPackage, "ODS has no sheets" if book.sheet_names.empty?
      book
    end

    def write(book, path)
      raise Error, "workbook has no sheets" if book.sheet_names.empty?
      raise UnsupportedFeature, "cannot translate xlsx formulas to ODS" if book.source_format == :xlsx && book.sheet_names.any? { |name| book.each_cell(name).any? { |_r, _c, cell| cell.formula } }
      raise UnsupportedFeature, "cannot write xlsx formatting to ODS" if book.source&.formatted?
      parts = {
        "mimetype" => MIME,
        "META-INF/manifest.xml" => manifest_xml,
        "content.xml" => content_xml(book)
      }
      Package.write(parts, path, first_stored: "mimetype")
    end

    def check_manifest(bytes)
      root = Package.xml(bytes)
      Package.check(root, MANIFEST, "manifest", attributes: [[MANIFEST, "version"]], children: [[MANIFEST, "file-entry"]])
      entries = root.elements.to_h do |entry|
        Package.check(entry, MANIFEST, "file-entry", attributes: [[MANIFEST, "full-path"], [MANIFEST, "media-type"]])
        [entry[MANIFEST, "full-path"], entry[MANIFEST, "media-type"]]
      end
      raise InvalidPackage, "duplicate ODS manifest entry" if entries.length != root.elements.length
      raise UnsupportedFeature, "unsupported ODS manifest" unless entries == {"/" => MIME, "content.xml" => "text/xml"}
    end

    def parse_table(element, book)
      Package.check(element, TABLE, "table", attributes: [[TABLE, "name"]], children: [[TABLE, "table-row"]])
      name = element[TABLE, "name"]
      raise InvalidPackage, "missing sheet name" unless name
      book.add_sheet(name)
      row_number = 1
      element.elements.each do |row|
        Package.check(row, TABLE, "table-row", attributes: [[TABLE, "number-rows-repeated"]], children: [[TABLE, "table-cell"]])
        repeat = count(row[TABLE, "number-rows-repeated"])
        raise InvalidPackage, "row out of range" if row_number + repeat - 1 > Workbook::MAX_ROWS
        column_number = 1
        row.elements.each do |cell|
          Package.check(cell, TABLE, "table-cell", attributes: [[TABLE, "number-columns-repeated"], [TABLE, "formula"], [OFFICE, "value-type"], [OFFICE, "value"], [OFFICE, "boolean-value"], [OFFICE, "string-value"]], children: [[TEXT, "p"]])
          columns = count(cell[TABLE, "number-columns-repeated"])
          raise InvalidPackage, "column out of range" if column_number + columns - 1 > Workbook::MAX_COLUMNS
          formula = cell[TABLE, "formula"]
          raise UnsupportedFeature, "unsupported ODS formula syntax" if formula && !formula.start_with?("of:=")
          raise InvalidPackage, "OpenFormula namespace is not bound" if formula && cell.namespaces["of"] != OF
          value = parse_value(cell)
          raise UnsupportedFeature, "ODS formula requires a cached value" if formula && value.nil?
          populated = !value.nil? || formula
          raise UnsupportedFeature, "repeated populated rows are not supported" if repeat > 1 && populated
          raise UnsupportedFeature, "repeated populated cells are not supported" if columns > 1 && populated
          book.set(name, row_number, column_number, value, formula:) if populated
          column_number += columns
        end
        row_number += repeat
      end
    end

    def parse_value(cell)
      paragraphs = cell.elements
      raise UnsupportedFeature, "multiline or rich text is not supported" if paragraphs.length > 1
      type = cell[OFFICE, "value-type"]
      values = %w[value boolean-value string-value].select { |key| cell[OFFICE, key] }
      allowed = {nil => [], "string" => ["string-value"], "float" => ["value"], "boolean" => ["boolean-value"]}[type]
      raise UnsupportedFeature, "unsupported ODS value type: #{type}" unless allowed
      raise UnsupportedFeature, "conflicting ODS value attributes" unless (values - allowed).empty?
      case type
      when nil
        raise InvalidPackage, "text without a value type" unless paragraphs.empty?
        nil
      when "string"
        raise UnsupportedFeature, "ODS string display text is required" if paragraphs.empty?
        text = paragraph_text(paragraphs.first)
        raise InvalidPackage, "string cache differs from display text" if (cell[OFFICE, "string-value"] || text) != text
        text
      when "float"
        raise UnsupportedFeature, "formatted numeric display text" unless paragraphs.empty?
        XLSX.number(cell[OFFICE, "value"])
      when "boolean"
        raise UnsupportedFeature, "formatted boolean display text" unless paragraphs.empty?
        {"true" => true, "false" => false}.fetch(cell[OFFICE, "boolean-value"]) { raise InvalidPackage, "invalid ODS boolean" }
      end
    end

    def paragraph_text(paragraph)
      Package.check(paragraph, TEXT, "p", children: [[TEXT, "s"], [TEXT, "tab"], [TEXT, "line-break"]], text: true)
      if paragraph.text.match?(/\A | \z| {2}|[\t\r\n]/)
        raise UnsupportedFeature, "ODS string whitespace needs text:s, tab, or line-break markup"
      end

      paragraph.children.each_with_object(+"") do |child, text|
        if child.is_a?(String) then text << child
        elsif child.name == "s"
          Package.check(child, TEXT, "s", attributes: [[TEXT, "c"]])
          spaces = count(child[TEXT, "c"])
          raise Error, "cell text exceeds 32767 UTF-16 units" if text.length + spaces > Workbook::MAX_TEXT
          text << " " * spaces
        else
          Package.check(child, TEXT, child.name)
          text << (child.name == "tab" ? "\t" : "\n")
        end
      end
    end

    def count(value)
      return 1 unless value
      raise InvalidPackage, "invalid repeat count" unless value.length <= 7 && value.match?(/\A[1-9]\d*\z/)
      Integer(value, 10)
    end

    def manifest_xml
      root = REXML::Element.new("manifest:manifest")
      root.add_attributes("xmlns:manifest" => MANIFEST, "manifest:version" => "1.3")
      root.add_element("manifest:file-entry").add_attributes("manifest:full-path" => "/", "manifest:media-type" => MIME)
      root.add_element("manifest:file-entry").add_attributes("manifest:full-path" => "content.xml", "manifest:media-type" => "text/xml")
      Package.render(root)
    end

    def content_xml(book)
      xml = +"#{Package::DECLARATION}<office:document-content xmlns:of='#{OF}' xmlns:office='#{OFFICE}' xmlns:table='#{TABLE}' xmlns:text='#{TEXT}' office:version='1.3'><office:body><office:spreadsheet>"
      book.sheet_names.each do |name|
        xml << "<table:table table:name='#{Package.escape_attribute(name)}'>"
        previous_row = previous_column = 0
        book.each_cell(name) do |row, column, cell|
          raise UnsupportedFeature, "ODS formula must start with of:=" if cell.formula && !cell.formula.start_with?("of:=")
          if row != previous_row
            xml << "</table:table-row>" if previous_row.positive?
            gap = row - previous_row - 1
            xml << "<table:table-row table:number-rows-repeated='#{gap}'/>" if gap.positive?
            xml << "<table:table-row>"
            previous_row = row
            previous_column = 0
          end
          gap = column - previous_column - 1
          xml << "<table:table-cell table:number-columns-repeated='#{gap}'/>" if gap.positive?
          previous_column = column
          formula = " table:formula='#{Package.escape_attribute(cell.formula)}'" if cell.formula
          case cell.value
          when String
            xml << "<table:table-cell#{formula} office:string-value='#{Package.escape_attribute(cell.value)}' office:value-type='string'><text:p>#{markup(cell.value)}</text:p></table:table-cell>"
          when TrueClass, FalseClass then xml << "<table:table-cell#{formula} office:boolean-value='#{cell.value}' office:value-type='boolean'/>"
          when Numeric then xml << "<table:table-cell#{formula} office:value='#{cell.value}' office:value-type='float'/>"
          when CellError then raise UnsupportedFeature, "ODS has no error values"
          when NilClass
            raise UnsupportedFeature, "ODS formula requires a cached value"
          end
        end
        xml << "</table:table-row>" if previous_row.positive?
        xml << "</table:table>"
      end
      xml << "</office:spreadsheet></office:body></office:document-content>"
    end

    # A reader collapses literal whitespace in a paragraph, except for a single
    # space between other characters.
    def markup(text)
      raise UnsupportedFeature, "ODS strings cannot contain carriage returns" if text.include?("\r")

      Package.escape(text).gsub(/(?<![^\t\n]) +| {2,}| +(?![^\t\n])|\t|\n/) do |space|
        case space
        when "\t" then "<text:tab/>"
        when "\n" then "<text:line-break/>"
        else "<text:s text:c='#{space.length}'/>"
        end
      end
    end
  end
end
