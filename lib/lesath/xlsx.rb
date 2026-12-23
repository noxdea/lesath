# frozen_string_literal: true

module Lesath
  module XLSX
    MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    DOC_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
    TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
    WORKBOOK_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
    SHEET_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
    module_function

    def read(path)
      parts = Package.read(path)
      root_rels(parts.fetch("_rels/.rels") { raise InvalidPackage, "missing root relationships" })
      relationships = workbook_rels(parts.fetch("xl/_rels/workbook.xml.rels") { raise InvalidPackage, "missing workbook relationships" })
      workbook_xml = parts.fetch("xl/workbook.xml") { raise InvalidPackage, "missing workbook" }
      names = workbook_sheets(workbook_xml)
      expected = ["[Content_Types].xml", "_rels/.rels", "xl/workbook.xml", "xl/_rels/workbook.xml.rels"]
      book = Workbook.new(source_format: :xlsx)
      names.each do |name, id|
        target = relationships.delete(id) { raise InvalidPackage, "sheet relationship missing: #{id}" }
        expected << target
        book.add_sheet(name)
        parse_sheet(parts.fetch(target) { raise InvalidPackage, "sheet part missing: #{target}" }, book, name)
      end
      raise UnsupportedFeature, "unused workbook relationship" unless relationships.empty?
      raise UnsupportedFeature, "unsupported package parts: #{(parts.keys - expected).join(', ')}" unless (parts.keys - expected).empty?
      content_types(parts.fetch("[Content_Types].xml") { raise InvalidPackage, "missing content types" }, expected)
      book
    end

    def write(book, path)
      raise Error, "workbook has no sheets" if book.sheet_names.empty?
      raise UnsupportedFeature, "cannot translate ODS formulas to xlsx" if book.source_format == :ods && book.sheet_names.any? { |name| book.each_cell(name).any? { |_r, _c, cell| cell.formula } }

      parts = {}
      parts["[Content_Types].xml"] = types_xml(book.sheet_names.length)
      parts["_rels/.rels"] = relationships_xml([["rId1", WORKBOOK_REL, "xl/workbook.xml"]])
      parts["xl/workbook.xml"] = workbook_xml(book.sheet_names)
      parts["xl/_rels/workbook.xml.rels"] = relationships_xml(book.sheet_names.each_index.map { |index| ["rId#{index + 1}", SHEET_REL, "worksheets/sheet#{index + 1}.xml"] })
      book.sheet_names.each_with_index { |name, index| parts["xl/worksheets/sheet#{index + 1}.xml"] = sheet_xml(book, name) }
      Package.write(parts, path)
    end

    def root_rels(bytes)
      root = Package.xml(bytes)
      Package.check(root, PKG_REL, "Relationships", children: [[PKG_REL, "Relationship"]])
      rels = root.elements
      raise InvalidPackage, "invalid root relationships" unless rels.length == 1
      rel = Package.check(rels.first, PKG_REL, "Relationship", attributes: [["", "Id"], ["", "Type"], ["", "Target"]])
      raise UnsupportedFeature, "unsupported root relationship" unless rel["", "Type"] == WORKBOOK_REL && rel["", "Target"] == "xl/workbook.xml"
    end

    def workbook_rels(bytes)
      root = Package.xml(bytes)
      Package.check(root, PKG_REL, "Relationships", children: [[PKG_REL, "Relationship"]])
      relationships = root.elements.to_h do |rel|
        Package.check(rel, PKG_REL, "Relationship", attributes: [["", "Id"], ["", "Type"], ["", "Target"]])
        raise UnsupportedFeature, "unsupported workbook relationship" unless rel["", "Type"] == SHEET_REL
        target = rel["", "Target"]
        raise UnsupportedFeature, "unsafe worksheet relationship" unless target&.match?(/\Aworksheets\/sheet\d+\.xml\z/)
        [rel["", "Id"], "xl/#{target}"]
      end
      raise InvalidPackage, "duplicate workbook relationship" if relationships.length != root.elements.length
      relationships
    end

    def workbook_sheets(bytes)
      root = Package.xml(bytes)
      Package.check(root, MAIN, "workbook", children: [[MAIN, "sheets"], [MAIN, "calcPr"]])
      sheets = root.elements.select { |element| element.name == "sheets" }
      raise InvalidPackage, "missing sheets" unless sheets.length == 1
      root.elements.select { |element| element.name == "calcPr" }.each do |element|
        Package.check(element, MAIN, "calcPr", attributes: [["", "fullCalcOnLoad"]])
      end
      Package.check(sheets.first, MAIN, "sheets", children: [[MAIN, "sheet"]])
      names = sheets.first.elements.map do |sheet|
        Package.check(sheet, MAIN, "sheet", attributes: [["", "name"], ["", "sheetId"], [DOC_REL, "id"]])
        [sheet["", "name"], sheet[DOC_REL, "id"]]
      end
      raise InvalidPackage, "workbook has no sheets" if names.empty? || names.any? { |name, id| !name || !id }
      names
    end

    def content_types(bytes, expected)
      root = Package.xml(bytes)
      Package.check(root, TYPES, "Types", children: [[TYPES, "Default"], [TYPES, "Override"]])
      overrides = root.elements.filter_map do |element|
        if element.name == "Default"
          Package.check(element, TYPES, "Default", attributes: [["", "Extension"], ["", "ContentType"]])
          raise UnsupportedFeature, "unsupported content type" unless element["", "Extension"] == "rels" && element["", "ContentType"] == "application/vnd.openxmlformats-package.relationships+xml"
          nil
        else
          Package.check(element, TYPES, "Override", attributes: [["", "PartName"], ["", "ContentType"]])
          part = element["", "PartName"].to_s.delete_prefix("/")
          expected_type = part == "xl/workbook.xml" ? "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml" : "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
          raise UnsupportedFeature, "unsupported part content type" unless element["", "ContentType"] == expected_type
          part
        end
      end
      raise UnsupportedFeature, "content types do not match workbook parts" unless overrides.sort == (expected - ["[Content_Types].xml", "_rels/.rels", "xl/_rels/workbook.xml.rels"]).sort
    end

    def parse_sheet(bytes, book, name)
      root = Package.xml(bytes)
      Package.check(root, MAIN, "worksheet", children: [[MAIN, "sheetData"]])
      data = root.elements
      raise InvalidPackage, "missing sheet data" unless data.length == 1
      Package.check(data.first, MAIN, "sheetData", children: [[MAIN, "row"]])
      data.first.elements.each do |row|
        Package.check(row, MAIN, "row", attributes: [["", "r"]], children: [[MAIN, "c"]])
        row_number = row["", "r"].to_i
        row.elements.each { |cell| parse_cell(cell, book, name, row_number) }
      end
    end

    def parse_cell(element, book, name, row_number)
      Package.check(element, MAIN, "c", attributes: [["", "r"], ["", "t"], ["", "s"]], children: [[MAIN, "f"], [MAIN, "v"], [MAIN, "is"]])
      elements = element.elements
      parts = elements.to_h { |child| [child.name, child] }
      raise InvalidPackage, "duplicate cell child" if parts.length != elements.length
      raise UnsupportedFeature, "cell style is not supported" if element["", "s"] && element["", "s"] != "0"
      reference = element["", "r"]
      raise InvalidPackage, "invalid cell reference" unless reference&.match?(/\A[A-Z]+[1-9]\d*\z/)
      letters, row = reference.match(/\A([A-Z]+)(\d+)\z/).captures
      column = letters.bytes.reduce(0) { |value, byte| value * 26 + byte - 64 }
      row = row.to_i
      raise InvalidPackage, "cell outside row" unless row_number == row
      raise InvalidPackage, "duplicate cell: #{reference}" if book.cell(name, row, column)
      formula, value, inline = parts.values_at("f", "v", "is")
      Package.check(formula, MAIN, "f", text: true) if formula
      Package.check(value, MAIN, "v", text: true) if value
      if inline
        Package.check(inline, MAIN, "is", children: [[MAIN, "t"]])
        raise UnsupportedFeature, "rich text is not supported" unless inline.elements.length == 1
        text = Package.check(inline.elements.first, MAIN, "t", attributes: [[Package::XML, "space"]], text: true)
        if whitespace_sensitive?(text.text) && text[Package::XML, "space"] != "preserve"
          raise UnsupportedFeature, "inline string needs xml:space=preserve"
        end
      end
      raise InvalidPackage, "conflicting cell values" if inline && value
      type = element["", "t"] || "n"
      parsed = case type
      when "inlineStr" then text ? unescape(text.text) : ""
      when "str" then value ? unescape(value.text) : ""
      when "b" then {"1" => true, "0" => false}.fetch(value&.text) { raise InvalidPackage, "invalid boolean" }
      when "n" then value ? number(value.text) : nil
      else raise UnsupportedFeature, "unsupported cell type: #{type}"
      end
      raise InvalidPackage, "missing inline string" if type == "inlineStr" && !inline
      raise InvalidPackage, "unexpected inline string" if type != "inlineStr" && inline
      raise UnsupportedFeature, "inline formula is not supported" if formula && inline
      raise InvalidPackage, "empty formula" if formula && formula.text.empty?
      raise UnsupportedFeature, "formula requires a cached value" if formula && !value
      raise UnsupportedFeature, "formula requires a cached value" if formula && parsed.nil?
      book.set(name, row, column, parsed, formula: formula && "=#{formula.text}")
    end

    def number(text)
      raise InvalidPackage, "invalid number" unless text&.match?(/\A[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?\z/)
      value = text.match?(/\A[+-]?\d+\z/) ? Integer(text, 10) : Float(text.sub(/\.(?!\d)/, "")) # Float("5.") fails before Ruby 3.4.
      raise InvalidPackage, "non-finite number" unless value.finite?
      value
    end

    def relationships_xml(entries)
      root = REXML::Element.new("Relationships")
      root.add_attribute("xmlns", PKG_REL)
      entries.each do |id, type, target|
        rel = root.add_element("Relationship")
        rel.add_attributes("Id" => id, "Type" => type, "Target" => target)
      end
      Package.render(root)
    end

    def types_xml(count)
      root = REXML::Element.new("Types")
      root.add_attribute("xmlns", TYPES)
      root.add_element("Default").add_attributes("Extension" => "rels", "ContentType" => "application/vnd.openxmlformats-package.relationships+xml")
      root.add_element("Override").add_attributes("PartName" => "/xl/workbook.xml", "ContentType" => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")
      count.times do |index|
        root.add_element("Override").add_attributes("PartName" => "/xl/worksheets/sheet#{index + 1}.xml", "ContentType" => "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml")
      end
      Package.render(root)
    end

    def workbook_xml(names)
      xml = +"#{Package::DECLARATION}<workbook xmlns:r='#{DOC_REL}' xmlns='#{MAIN}'><sheets>"
      names.each_with_index do |name, index|
        xml << "<sheet r:id='rId#{index + 1}' name='#{Package.escape_attribute(name)}' sheetId='#{index + 1}'/>"
      end
      xml << "</sheets><calcPr fullCalcOnLoad='1'/></workbook>"
    end

    def sheet_xml(book, name)
      xml = +"#{Package::DECLARATION}<worksheet xmlns='#{MAIN}'>"
      previous = nil
      book.each_cell(name) do |row, column, cell|
        raise UnsupportedFeature, "xlsx formula must start with =" if cell.formula && !cell.formula.start_with?("=")
        xml << (previous ? "</row>" : "<sheetData>") << "<row r='#{row}'>" if row != previous
        previous = row
        type = case cell.value
        when String then cell.formula ? " t='str'" : " t='inlineStr'"
        when TrueClass, FalseClass then " t='b'"
        end
        xml << "<c r='#{reference(row, column)}'#{type}>"
        xml << "<f>#{Package.escape(cell.formula.delete_prefix("="))}</f>" if cell.formula
        case cell.value
        when String
          text = escape(cell.value)
          if cell.formula
            xml << "<v>#{Package.escape(text)}</v>"
          else
            xml << "<is><t#{" xml:space='preserve'" if whitespace_sensitive?(text)}>#{Package.escape(text)}</t></is>"
          end
        when TrueClass, FalseClass then xml << "<v>#{cell.value ? 1 : 0}</v>"
        when Numeric then xml << "<v>#{cell.value}</v>"
        end
        xml << "</c>"
      end
      xml << (previous ? "</row></sheetData></worksheet>" : "<sheetData/></worksheet>")
    end

    # SpreadsheetML strings spell characters that XML would lose as _xHHHH_, so
    # text that already looks like one needs its underscore spelled that way.
    def escape(text) = text.gsub(/_(?=x\h{4}_)/, "_x005F_").gsub("\r", "_x000D_")

    def unescape(text) = text.gsub(/_x(\h{4})_/) { [Integer(Regexp.last_match(1), 16)].pack("U") }

    def reference(row, column)
      letters = +""
      while column.positive?
        column, remainder = (column - 1).divmod(26)
        letters.prepend((65 + remainder).chr)
      end
      "#{letters}#{row}"
    end

    def whitespace_sensitive?(text)
      text.match?(/\A\s|\s\z|[ \t]{2}|[\r\n\t]/)
    end
  end
end
