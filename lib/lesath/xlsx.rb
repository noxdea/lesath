# frozen_string_literal: true

module Lesath
  module XLSX
    MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    DOC_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
    TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
    WORKBOOK_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
    SHEET_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
    RELS_TYPE = "application/vnd.openxmlformats-package.relationships+xml"
    WORKBOOK_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
    SHEET_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
    STYLES_REL = "#{DOC_REL}/styles"
    STRINGS_REL = "#{DOC_REL}/sharedStrings"
    CALC_REL = "#{DOC_REL}/calcChain"
    LINK_REL = "#{DOC_REL}/hyperlink"

    # Parts that no cell refers to by content, by relationship type. They are written back byte for byte.
    ROOT_PARTS = {
      "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" => "application/vnd.openxmlformats-package.core-properties+xml",
      "#{DOC_REL}/extended-properties" => "application/vnd.openxmlformats-officedocument.extended-properties+xml",
      "#{DOC_REL}/custom-properties" => "application/vnd.openxmlformats-officedocument.custom-properties+xml",
      "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail" => {"jpeg" => "image/jpeg", "png" => "image/png", "wmf" => "image/x-wmf", "emf" => "image/x-emf"}
    }.freeze
    METADATA_REL = "#{DOC_REL}/sheetMetadata"
    WORKBOOK_PARTS = {
      METADATA_REL => "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml",
      STYLES_REL => "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml",
      "#{DOC_REL}/theme" => "application/vnd.openxmlformats-officedocument.theme+xml",
      "http://schemas.microsoft.com/office/2017/10/relationships/person" => "application/vnd.ms-excel.person+xml"
    }.freeze
    # Shared strings become the text of their cells, and Excel rebuilds the calculation chain.
    READ_PARTS = {
      STRINGS_REL => "application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml",
      CALC_REL => "application/vnd.openxmlformats-officedocument.spreadsheetml.calcChain+xml"
    }.freeze
    TABLE_REL = "#{DOC_REL}/table"
    SHEET_PARTS = {
      "#{DOC_REL}/printerSettings" => "application/vnd.openxmlformats-officedocument.spreadsheetml.printerSettings",
      "#{DOC_REL}/drawing" => "application/vnd.openxmlformats-officedocument.drawing+xml",
      "#{DOC_REL}/vmlDrawing" => "application/vnd.openxmlformats-officedocument.vmlDrawing",
      "#{DOC_REL}/comments" => "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml",
      "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment" => "application/vnd.ms-excel.threadedcomments+xml",
      TABLE_REL => "application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml"
    }.freeze
    # What drawings and charts refer to.
    DRAWING_PARTS = {
      "#{DOC_REL}/image" => {"png" => "image/png", "jpeg" => "image/jpeg", "jpg" => "image/jpeg", "gif" => "image/gif", "bmp" => "image/bmp", "tiff" => "image/tiff",
                             "tif" => "image/tiff", "svg" => "image/svg+xml", "wmf" => "image/x-wmf", "emf" => "image/x-emf"},
      "#{DOC_REL}/chart" => "application/vnd.openxmlformats-officedocument.drawingml.chart+xml",
      "#{DOC_REL}/chartUserShapes" => "application/vnd.openxmlformats-officedocument.drawingml.chartshapes+xml",
      "#{DOC_REL}/themeOverride" => "application/vnd.openxmlformats-officedocument.themeOverride+xml",
      "#{DOC_REL}/diagramData" => "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml",
      "#{DOC_REL}/diagramLayout" => "application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml",
      "#{DOC_REL}/diagramQuickStyle" => "application/vnd.openxmlformats-officedocument.drawingml.diagramStyle+xml",
      "#{DOC_REL}/diagramColors" => "application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml",
      "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing" => "application/vnd.ms-office.drawingml.diagramDrawing+xml",
      "http://schemas.microsoft.com/office/2011/relationships/chartStyle" => "application/vnd.ms-office.chartstyle+xml",
      "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle" => "application/vnd.ms-office.chartcolorstyle+xml",
      "http://schemas.microsoft.com/office/2014/relationships/chartEx" => "application/vnd.ms-office.chartex+xml"
    }.freeze
    KEPT_NAME = %r{\A(?:docProps|xl(?:/(?:theme|printerSettings|drawings|charts|media|comments|threadedComments|persons|tables|diagrams))?)/
                   [A-Za-z0-9_.-]+\.(?:xml|bin|vml|png|jpe?g|gif|bmp|tiff?|svg|wmf|emf)\z}x

    # What the elements that every cell repeats can have.
    ROW_ATTRIBUTES = %w[r spans s customFormat ht hidden customHeight outlineLevel collapsed thickTop thickBot ph].map { |name| ["", name] }.freeze
    CELL_ATTRIBUTES = %w[r t s cm].map { |name| ["", name] }.freeze
    CELL_CHILDREN = %w[f v is].map { |name| [MAIN, name] }.freeze
    FORMULA_ATTRIBUTES = %w[t ref si ca aca].map { |name| ["", name] }.freeze
    STRING_CHILDREN = %w[t r rPh phoneticPr].map { |name| [MAIN, name] }.freeze
    TEXT_ATTRIBUTES = [[Package::XML, "space"]].freeze
    MAX_FORMULA = 8_192
    MAX_STYLES = 64_000
    STYLES = "<styleSheet xmlns='#{MAIN}'><fonts count='1'><font><sz val='11'/><name val='Calibri'/></font></fonts>" \
      "<fills count='2'><fill><patternFill patternType='none'/></fill><fill><patternFill patternType='gray125'/></fill></fills>" \
      "<borders count='1'><border/></borders><cellStyleXfs count='1'><xf/></cellStyleXfs><cellXfs count='1'><xf numFmtId='0' xfId='0'/></cellXfs><cellStyles count='1'><cellStyle name='Normal' xfId='0' builtinId='0'/></cellStyles></styleSheet>"

    # Codes for the number format ids that a file refers to without defining them.
    NUMBER_FORMATS = {
      0 => "General", 1 => "0", 2 => "0.00", 3 => "#,##0", 4 => "#,##0.00", 9 => "0%", 10 => "0.00%", 11 => "0.00E+00",
      12 => "# ?/?", 13 => "# ??/??", 14 => "mm-dd-yy", 15 => "d-mmm-yy", 16 => "d-mmm", 17 => "mmm-yy", 18 => "h:mm AM/PM",
      19 => "h:mm:ss AM/PM", 20 => "h:mm", 21 => "h:mm:ss", 22 => "m/d/yy h:mm", 37 => "#,##0 ;(#,##0)", 38 => "#,##0 ;[Red](#,##0)",
      39 => "#,##0.00;(#,##0.00)", 40 => "#,##0.00;[Red](#,##0.00)", 45 => "mm:ss", 46 => "[h]:mm:ss", 47 => "mmss.0", 48 => "##0.0E+0", 49 => "@"
    }.freeze

    # Marks a formula whose range follows its results. Without it, Excel shows {=...} and keeps the range.
    DYNAMIC_ARRAY = "XLDAPR"
    METADATA = "#{Package::DECLARATION}<metadata xmlns='#{MAIN}' xmlns:xda='http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray'>" \
      "<metadataTypes count='1'><metadataType name='#{DYNAMIC_ARRAY}' minSupportedVersion='120000' copy='1' pasteAll='1' pasteValues='1' merge='1' splitFirst='1' rowColShift='1' clearFormats='1' clearComments='1' assign='1' coerce='1' cellMeta='1'/></metadataTypes>" \
      "<futureMetadata name='#{DYNAMIC_ARRAY}' count='1'><bk><extLst><ext uri='{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}'><xda:dynamicArrayProperties fDynamic='1' fCollapsed='0'/></ext></extLst></bk></futureMetadata>" \
      "<cellMetadata count='1'><bk><rc t='1' v='0'/></bk></cellMetadata></metadata>".freeze

    Relationship = Struct.new(:id, :type, :target, :mode)

    # What surrounds the cells of a sheet, and what a cell has besides its value:
    # style indexes, the markup of rich text, the attributes of array formulas,
    # and the column names of tables, all by [row, column].
    Layout = Struct.new(:open, :before, :data, :after, :close, :state, :rows, :styles, :strings, :arrays, :headers, :relationships, keyword_init: true) do
      def self.blank = new(open: "<worksheet xmlns='#{MAIN}'>", before: "", data: "", after: "", close: "</worksheet>",
                           rows: {}, styles: {}, strings: {}, arrays: {}, headers: {}, relationships: [])
      def plain? = [before, after, rows, styles, strings, arrays, relationships].all?(&:empty?) && state.nil?
    end

    Source = Struct.new(:parts, :root, :workbook, :open, :before, :data, :after, :close, :layouts, :formats, :date1904, :added, :dynamic, keyword_init: true) do
      def self.blank = new(parts: {}, root: [], workbook: [], open: "<workbook xmlns:r='#{DOC_REL}' xmlns='#{MAIN}'>", before: "", data: "",
                           after: "<calcPr fullCalcOnLoad='1'/>", close: "</workbook>", layouts: {}, formats: ["General"], date1904: false, added: [])
      def layout(sheet) = layouts[sheet] || Layout.blank
      def formatted? = parts.any? || !before.empty? || after != Source.blank.after || !layouts.values.all?(&:plain?)
      def number_format(sheet, row, column) = formats[layout(sheet).styles[[row, column]] || 0]

      # Gives a cell its own style with another number format. Added styles refer to the one they come from.
      def format(sheet, row, column, code)
        styles = (layouts[sheet] ||= Layout.blank).styles
        base = styles[[row, column]] || 0
        return if formats[base] == code
        raise Error, "too many styled cells" if !styles.key?([row, column]) && styles.length >= Workbook::MAX_CELLS
        first = formats.length - added.length
        base = added[base - first].first if base >= first
        return styles[[row, column]] = base if formats[base] == code
        index = added.index([base, code])
        unless index
          raise Error, "too many styles" if formats.length >= MAX_STYLES
          self.formats += [code]
          index = added.push([base, code]).length - 1
        end
        styles[[row, column]] = first + index
      end
    end

    # What parsing the sheets of one file shares. Repeated strings and formulas can
    # unfold to far more text than the file holds, so the total is limited.
    Context = Struct.new(:strings, :formats, :records, :text_left) do
      def spend(text)
        self.text_left -= text.bytesize
        raise InvalidPackage, "repeated text is too large" if text_left.negative?

        text
      end
    end
    module_function

    def read(path)
      parts = Package.read(path)
      types = {"_rels/.rels" => RELS_TYPE, "xl/workbook.xml" => WORKBOOK_TYPE, "xl/_rels/workbook.xml.rels" => RELS_TYPE}
      source = Source.blank
      main, others = relationships(part(parts, "_rels/.rels", "root relationships"), "").partition { |rel| rel.type == WORKBOOK_REL }
      raise UnsupportedFeature, "unsupported root relationship" unless main.map(&:target) == ["xl/workbook.xml"]
      source.root = keep(others, ROOT_PARTS, parts, source, types)

      rels = relationships(part(parts, "xl/_rels/workbook.xml.rels", "workbook relationships"), "xl")
      sheets = workbook_sheets(part(parts, "xl/workbook.xml", "workbook"), source)
      sheet_rels, others = rels.partition { |rel| rel.type == SHEET_REL }
      read_rels, others = others.partition { |rel| READ_PARTS.key?(rel.type) }
      read_rels.each { |rel| types[rel.target] = READ_PARTS.fetch(rel.type) }
      source.workbook = keep(others, WORKBOOK_PARTS, parts, source, types)
      raise InvalidPackage, "duplicate workbook relationship" if (read_rels + others).uniq(&:type).length != (read_rels + others).length

      styles = others.find { |rel| rel.type == STYLES_REL }
      source.formats = number_formats(parts.fetch(styles.target)) if styles
      strings = read_rels.find { |rel| rel.type == STRINGS_REL }
      strings = strings ? shared_strings(part(parts, strings.target, "shared strings")) : []
      metadata = others.find { |rel| rel.type == METADATA_REL }
      records, source.dynamic = metadata ? metadata_records(parts.fetch(metadata.target)) : 0
      context = Context.new(strings, source.formats, records, Package::MAX_TOTAL)
      book = Workbook.new(source_format: :xlsx)
      targets = sheet_rels.to_h { |rel| [rel.id, rel.target] }
      sheets.each do |name, id, state|
        target = targets.delete(id) { raise InvalidPackage, "sheet relationship missing: #{id}" }
        raise UnsupportedFeature, "unsafe worksheet relationship" unless target.match?(%r{\Axl/worksheets/[A-Za-z0-9_.-]+\.xml\z}) && !types.key?(target)
        types[target] = SHEET_TYPE
        rels_name = target.sub("worksheets/", "worksheets/_rels/") + ".rels"
        layout = Layout.blank
        layout.state = state
        if parts.key?(rels_name)
          types[rels_name] = RELS_TYPE
          links, others = relationships(parts[rels_name], "xl/worksheets").partition { |rel| rel.type == LINK_REL && rel.mode == "External" }
          layout.relationships = links + keep(others, SHEET_PARTS, parts, source, types)
        end
        book.add_sheet(name)
        parse_sheet(part(parts, target, "sheet part"), book, name, layout, context)
        layout.relationships.each { |rel| table_headers(parts.fetch(rel.target.delete_prefix("/")), book, name, layout) if rel.type == TABLE_REL }
        source.layouts[name] = layout
      end
      raise UnsupportedFeature, "unused workbook relationship" unless targets.empty?
      unknown = parts.keys - types.keys - ["[Content_Types].xml"]
      raise UnsupportedFeature, "unsupported package parts: #{unknown.join(', ')}" unless unknown.empty?
      content_types(part(parts, "[Content_Types].xml", "content types"), types)
      book.source = source
      book
    end

    def write(book, path)
      raise Error, "workbook has no sheets" if book.sheet_names.empty?
      raise UnsupportedFeature, "cannot translate ODS formulas to xlsx" if book.source_format == :ods && book.sheet_names.any? { |name| book.each_cell(name).any? { |_r, _c, cell| cell.formula } }

      source = book.source || Source.blank
      types = {"xl/workbook.xml" => WORKBOOK_TYPE}
      parts = {"[Content_Types].xml" => nil}
      parts["_rels/.rels"] = relationships_xml([Relationship.new("rId1", WORKBOOK_REL, "xl/workbook.xml"), *numbered(source.root, 2)])
      parts["xl/workbook.xml"] = workbook_xml(book.sheet_names, source)
      sheets = book.sheet_names.each_index.map { |index| Relationship.new("rId#{index + 1}", SHEET_REL, "worksheets/sheet#{index + 1}.xml") }
      styles = source.workbook.find { |rel| rel.type == STYLES_REL }
      kept = styles || source.added.empty? ? source.workbook : [*source.workbook, styles = Relationship.new(nil, STYLES_REL, "/xl/styles.xml")]
      if source.dynamic.nil? && kept.none? { |rel| rel.type == METADATA_REL } && source.layouts.each_value.any? { |layout| layout.arrays.each_value.any? { |_formula, _range, record| record == :dynamic } }
        kept = [*kept, Relationship.new(nil, METADATA_REL, "/xl/metadata.xml")]
        parts["xl/metadata.xml"] = METADATA
        types["xl/metadata.xml"] = WORKBOOK_PARTS.fetch(METADATA_REL)
        dynamic = 1
      end
      parts["xl/_rels/workbook.xml.rels"] = relationships_xml(sheets + numbered(kept, sheets.length + 1))
      book.sheet_names.each_with_index do |name, index|
        parts["xl/worksheets/sheet#{index + 1}.xml"] = sheet_xml(book, name, dynamic || source.dynamic)
        types["xl/worksheets/sheet#{index + 1}.xml"] = SHEET_TYPE
        rels = source.layout(name).relationships
        parts["xl/worksheets/_rels/sheet#{index + 1}.xml.rels"] = relationships_xml(rels) unless rels.empty?
      end
      source.parts.each do |name, (bytes, type)|
        parts[name] = bytes
        types[name] = type unless type == RELS_TYPE
      end
      unless source.added.empty?
        name = styles.target.delete_prefix("/")
        parts[name] = styles_xml(parts.fetch(name, STYLES), source.added)
        types[name] = WORKBOOK_PARTS.fetch(STYLES_REL)
      end
      parts["[Content_Types].xml"] = types_xml(types)
      Package.write(parts, path)
    end

    def part(parts, name, label) = parts.fetch(name) { raise InvalidPackage, "missing #{label}" }

    # Resolves each target against the folder of the part that has the relationships.
    def relationships(bytes, folder)
      root = Package.xml(bytes)
      Package.check(root, PKG_REL, "Relationships", children: [[PKG_REL, "Relationship"]])
      found = root.elements.map do |rel|
        Package.check(rel, PKG_REL, "Relationship", attributes: [["", "Id"], ["", "Type"], ["", "Target"], ["", "TargetMode"]])
        id, type, target, mode = %w[Id Type Target TargetMode].map { |name| rel["", name] }
        raise InvalidPackage, "incomplete relationship" unless id && type && target
        Relationship.new(id, type, mode == "External" ? target : resolve(target, folder), mode)
      end
      raise InvalidPackage, "duplicate relationship" if found.uniq(&:id).length != found.length
      found
    end

    def resolve(target, folder)
      path = target.start_with?("/") ? target : "#{folder}/#{target}"
      path.split("/").each_with_object([]) do |segment, folders|
        segment == ".." ? folders.pop : folders << segment unless segment.empty? || segment == "."
      end.join("/")
    end

    def keep(relationships, supported, parts, source, types)
      relationships.map do |rel|
        type = supported.fetch(rel.type) { raise UnsupportedFeature, "unsupported relationship: #{rel.type}" }
        raise UnsupportedFeature, "unsupported part name: #{rel.target}" if rel.mode == "External" || !rel.target.match?(KEPT_NAME)
        type = type.fetch(rel.target[/[^.]+\z/]) { raise UnsupportedFeature, "unsupported part name: #{rel.target}" } if type.is_a?(Hash)
        kept = Relationship.new(rel.id, rel.type, "/#{rel.target}")
        next kept if types[rel.target] == type && type.start_with?("image/") # Drawings can share an image.
        raise UnsupportedFeature, "part is used twice: #{rel.target}" if types.key?(rel.target)
        bytes = part(parts, rel.target, rel.target)
        Package.xml(bytes) if rel.target.end_with?(".xml")
        types[rel.target] = type
        source.parts[rel.target] = [bytes, type]
        keep_linked(rel.target, parts, source, types)
        kept
      end
    end

    # A kept part stays where it is, so its relationships stay as they are too.
    def keep_linked(target, parts, source, types)
      folder, name = File.split(target)
      rels_name = "#{folder}/_rels/#{name}.rels"
      return unless parts.key?(rels_name)

      types[rels_name] = RELS_TYPE
      source.parts[rels_name] = [parts[rels_name], RELS_TYPE]
      keep(relationships(parts[rels_name], folder).reject { |rel| rel.type == LINK_REL }, DRAWING_PARTS, parts, source, types)
    end

    # Excel repairs a file in which a table has other column names than its header cells.
    def table_headers(bytes, book, name, layout)
      root = Package.xml(bytes)
      reference = root["", "ref"].to_s.match(/\A([A-Z]{1,3})([1-9]\d{0,6})(?::|\z)/)
      raise InvalidPackage, "invalid table" unless root.namespace == MAIN && root.name == "table" && reference
      return if root["", "headerRowCount"] == "0"

      row, first = reference[2].to_i, column_number(reference[1])
      columns = root.elements.find { |element| element.name == "tableColumns" }&.elements.to_a
      columns.each_index { |index| layout.headers[[row, first + index]] = book.cell(name, row, first + index) }
    end

    def numbered(relationships, first)
      relationships.each_with_index.map { |rel, index| Relationship.new("rId#{first + index}", rel.type, rel.target, rel.mode) }
    end

    # Splits a parsed part around one child, whose content is generated again.
    def surround(root, root_name, name, target)
      elements = root.elements
      Package.check(root, MAIN, root_name, attributes: root.attributes.keys, children: elements.map { |element| [element.namespace, element.name] })
      at = elements.index { |element| element.namespace == MAIN && element.name == name }
      raise InvalidPackage, "missing #{name}" unless at && elements.count { |element| element.name == name } == 1
      before, after = [elements[...at], elements[at + 1..]]
      yield before, after if block_given?
      target.open = Package.open_tag(root)
      target.before, target.after = [before, after].map { |list| list.map { |element| Package.markup(element, root.namespaces) }.join }
      target.data = " xmlns='#{MAIN}'" unless root.namespaces[""] == MAIN
      target.close = "</#{root.qualified_name}>"
      [elements[at], before + after]
    end

    def linked_ids(elements)
      elements.flat_map { |element| element.attributes.filter_map { |(namespace, _name), value| value if namespace == DOC_REL } + linked_ids(element.elements) }
    end

    def workbook_sheets(bytes, source)
      root = Package.xml(bytes)
      sheets, others = surround(root, "workbook", "sheets", source) do |before, after|
        properties = before.find { |element| element.name == "workbookPr" }
        source.date1904 = %w[1 true].include?(properties && properties["", "date1904"])
        recalculate(after)
      end
      raise UnsupportedFeature, "unsupported workbook relationship" unless linked_ids(others).empty?
      Package.check(sheets, MAIN, "sheets", children: [[MAIN, "sheet"]])
      names = sheets.elements.map do |sheet|
        Package.check(sheet, MAIN, "sheet", attributes: [["", "name"], ["", "sheetId"], ["", "state"], [DOC_REL, "id"]])
        [sheet["", "name"], sheet[DOC_REL, "id"], sheet["", "state"]]
      end
      raise InvalidPackage, "workbook has no sheets" if names.empty? || names.any? { |name, id, _state| !name || !id }
      names
    end

    # Cached results can be stale after an edit, so the application has to calculate them again.
    def recalculate(elements)
      properties = elements.find { |element| element.namespace == MAIN && element.name == "calcPr" }
      unless properties
        properties = Package::Element.new("calcPr", MAIN, "calcPr", {}, {"" => MAIN}, [])
        previous = elements.rindex { |element| %w[functionGroups externalReferences definedNames].include?(element.name) }
        elements.insert(previous ? previous + 1 : 0, properties)
      end
      properties.attributes[["", "fullCalcOnLoad"]] = "1"
    end

    def workbook_element(source) = Package.xml("#{source.open}#{source.before}#{source.after}#{source.close}")

    def defined_names(source, sheet)
      names = workbook_element(source).elements.find { |element| element.name == "definedNames" }&.elements.to_a
      names.select { |element| element["", "localSheetId"]&.to_i == sheet }.to_h { |element| [element["", "name"], "=#{shown_formula(element.text)}"] }
    end

    def define_name(source, name, formula, sheet)
      root = workbook_element(source)
      after = root.elements.drop(Package.xml("#{source.open}#{source.before}#{source.close}").elements.length)
      build = ->(tag, attributes, children) { Package::Element.new(root.qualified_name.sub("workbook", tag), MAIN, tag, attributes, root.namespaces, children) }
      names = after.find { |element| element.name == "definedNames" }
      after.insert(after.index { |element| element.name == "calcPr" }, names = build.call("definedNames", {}, [])) unless names
      names.children = names.elements.reject { |element| element["", "name"].to_s.casecmp?(name) && element["", "localSheetId"]&.to_i == sheet }
      attributes = {["", "name"] => name, ["", "localSheetId"] => sheet&.to_s}.compact
      names.children << build.call("definedName", attributes, [stored_formula(formula.delete_prefix("="))]) if formula
      after.delete(names) if names.children.empty?
      source.after = after.map { |element| Package.markup(element, root.namespaces) }.join
    end

    def content_types(bytes, expected)
      root = Package.xml(bytes)
      Package.check(root, TYPES, "Types", children: [[TYPES, "Default"], [TYPES, "Override"]])
      defaults, overrides = %w[Default Override].zip(%w[Extension PartName]).map do |name, key|
        root.elements.select { |element| element.name == name }.to_h do |element|
          Package.check(element, TYPES, name, attributes: [["", key], ["", "ContentType"]])
          [element["", key].to_s.delete_prefix("/"), element["", "ContentType"]]
        end
      end
      matching = expected.all? { |part, type| (overrides[part] || defaults[part[/[^.]+\z/]]) == type }
      raise UnsupportedFeature, "content types do not match workbook parts" unless matching && (overrides.keys - expected.keys).empty?
    end

    def number_formats(bytes)
      root = Package.xml(bytes)
      raise InvalidPackage, "invalid styles" unless root.namespace == MAIN && root.name == "styleSheet"
      find = ->(parent, name) { root.elements.find { |element| element.name == parent }&.elements.to_a.select { |element| element.name == name } }
      codes = NUMBER_FORMATS.merge(find.call("numFmts", "numFmt").to_h { |format| [format["", "numFmtId"].to_i, format["", "formatCode"].to_s.freeze] })
      find.call("cellXfs", "xf").map { |style| codes[style["", "numFmtId"].to_i] }.then { |formats| formats.empty? ? ["General"] : formats }
    end

    # One element describes a range of columns, so the column is cut out of the range it is in.
    def resize_column(layout, column, width)
      root = Package.xml("#{layout.open}#{layout.before}#{layout.close}")
      build = ->(name, attributes) { Package::Element.new(root.qualified_name.sub("worksheet", name), MAIN, name, attributes, root.namespaces, []) }
      columns = root.elements.find { |element| element.name == "cols" } || build.call("cols", {}).tap { |element| root.children << element }
      ranges = columns.elements.to_h { |element| [element, [element["", "min"].to_i, element["", "max"].to_i]] }
      current = ranges.find { |_element, (first, last)| column.between?(first, last) }&.first || build.call("col", {})
      piece = lambda do |first, last, extra = {}|
        current.dup.tap { |element| element.attributes = current.attributes.merge({["", "min"] => first.to_s, ["", "max"] => last.to_s}, extra) } if first <= last
      end
      first, last = ranges.fetch(current, [column, column])
      pieces = [piece.call(first, column - 1), piece.call(column, column, ["", "width"] => width.to_f.to_s, ["", "customWidth"] => "1"), piece.call(column + 1, last)]
      columns.children = (columns.elements.reject { |element| element.equal?(current) } + pieces.compact).sort_by { |element| element["", "min"].to_i }
      layout.before = root.elements.map { |element| Package.markup(element, root.namespaces) }.join
    end

    # Copies the style that each added one comes from, with another number format.
    def styles_xml(bytes, added)
      root = Package.xml(bytes)
      find = ->(name) { root.elements.find { |element| element.namespace == MAIN && element.name == name } }
      styles = find.call("cellXfs")
      raise UnsupportedFeature, "styles without cell formats" unless styles&.elements&.any?
      build = ->(name, attributes) { Package::Element.new(root.qualified_name.sub("styleSheet", name), MAIN, name, attributes.transform_keys { |key| ["", key] }, root.namespaces, []) }
      codes = find.call("numFmts")
      root.children.unshift(codes = build.call("numFmts", {})) unless codes
      ids = NUMBER_FORMATS.invert.merge(codes.elements.to_h { |element| [element["", "formatCode"], element["", "numFmtId"].to_i] })
      originals = styles.elements
      added.each do |base, code|
        unless ids.key?(code)
          ids[code] = [163, *ids.values].max + 1
          codes.children << build.call("numFmt", "numFmtId" => ids[code].to_s, "formatCode" => code)
        end
        style = originals[base].dup
        style.attributes = style.attributes.merge(["", "numFmtId"] => ids[code].to_s, ["", "applyNumberFormat"] => "1")
        styles.children << style
      end
      root.children.delete(codes) if codes.elements.empty?
      [codes, styles].each { |list| list.attributes = list.attributes.merge(["", "count"] => list.elements.length.to_s) }
      Package::DECLARATION + Package.markup(root)
    end

    def shared_strings(bytes)
      root = Package.xml(bytes)
      Package.check(root, MAIN, "sst", attributes: [["", "count"], ["", "uniqueCount"]], children: [[MAIN, "si"]])
      root.elements.map { |element| string_item(element) }
    end

    # The text of a string, and its markup if it has more than text: runs with
    # their own font, or phonetic guides, which are not part of the text.
    def string_item(element)
      Package.check(element, MAIN, element.name, children: STRING_CHILDREN)
      elements = element.elements
      plain = elements.length == 1 && elements.first.name == "t"
      texts = plain ? elements : elements.flat_map do |child|
        case child.name
        when "t" then [child]
        when "r"
          Package.check(child, MAIN, "r", children: [[MAIN, "rPr"], [MAIN, "t"]])
          child.elements.select { |part| part.name == "t" }
        else []
        end
      end
      text = texts.map do |part|
        Package.check(part, MAIN, "t", attributes: TEXT_ATTRIBUTES, text: true)
        content = part.text
        # Excel leaves the attribute out for spaces and line breaks inside the text.
        if content.match?(/\A\s|\s\z/) && part[Package::XML, "space"] != "preserve"
          raise UnsupportedFeature, "string needs xml:space=preserve"
        end
        unescape(content)
      end.join
      [text, plain || elements.empty? ? nil : elements.map { |child| Package.markup(unprefixed(child), {"" => MAIN}) }.join]
    end

    # String markup moves between parts, which can declare different prefixes.
    def unprefixed(element)
      unless element.namespace == MAIN && element.attributes.keys.all? { |namespace, _name| ["", Package::XML].include?(namespace) }
        raise UnsupportedFeature, "unsupported string markup: #{element.qualified_name}"
      end
      children = element.children.map { |child| child.is_a?(String) ? child : unprefixed(child) }
      Package::Element.new(element.name, MAIN, element.name, element.attributes, {"" => MAIN, "xml" => Package::XML}, children)
    end

    def parse_sheet(bytes, book, name, layout, context)
      root = Package.xml(bytes)
      # The dimension only repeats which cells are used, and an edit can change that.
      data, others = surround(root, "worksheet", "sheetData", layout) { |before, _after| before.reject! { |element| element.name == "dimension" } }
      unless (linked_ids(others) - layout.relationships.map(&:id)).empty?
        raise InvalidPackage, "sheet relationship missing"
      end
      Package.check(data, MAIN, "sheetData", children: [[MAIN, "row"]])
      formulas = {}
      data.elements.each do |row|
        hints = row.attributes.keys.reject { |namespace, _name| namespace.empty? }
        raise UnsupportedFeature, "unsupported row namespace" unless hints.empty? || row.namespaces.equal?(root.namespaces)
        Package.check(row, MAIN, "row", attributes: hints.empty? ? ROW_ATTRIBUTES : ROW_ATTRIBUTES + hints, children: [[MAIN, "c"]])
        row_number = row["", "r"].to_i
        kept = row.attributes.reject { |(namespace, attribute), _value| namespace.empty? && %w[r spans].include?(attribute) }
        unless kept.empty?
          raise InvalidPackage, "invalid row: #{row["", "r"]}" unless row_number.between?(1, Workbook::MAX_ROWS) && !layout.rows.key?(row_number)
          style_index(row["", "s"], context)
          layout.rows[row_number] = Package.attribute_markup(row, kept)
        end
        row.elements.each { |cell| parse_cell(cell, book, name, row_number, layout, context, formulas) }
      end
    end

    def style_index(value, context)
      index = value ? value.to_i : 0
      raise UnsupportedFeature, "cell style is not supported" unless index.zero? || context.formats.length > 1
      raise InvalidPackage, "invalid style: #{value}" unless index.between?(0, context.formats.length - 1)
      index
    end

    def parse_cell(element, book, name, row_number, layout, context, formulas)
      Package.check(element, MAIN, "c", attributes: CELL_ATTRIBUTES, children: CELL_CHILDREN)
      elements = element.elements
      parts = elements.to_h { |child| [child.name, child] }
      raise InvalidPackage, "duplicate cell child" if parts.length != elements.length
      style = style_index(element["", "s"], context)
      reference = element["", "r"]
      raise InvalidPackage, "invalid cell reference" unless reference&.match?(/\A[A-Z]{1,3}[1-9]\d{0,6}\z/)
      letters, row = reference.match(/\A([A-Z]+)(\d+)\z/).captures
      column = column_number(letters)
      row = row.to_i
      raise InvalidPackage, "cell outside row" unless row_number == row
      raise InvalidPackage, "duplicate cell: #{reference}" if book.cell(name, row, column) || layout.styles.key?([row, column])
      # A blank cell without a style still hides the style of its row or column.
      if style.positive? || elements.empty?
        raise Error, "too many styled cells" if layout.styles.length >= Workbook::MAX_CELLS
        raise InvalidPackage, "cell coordinates out of range" if row > Workbook::MAX_ROWS || column > Workbook::MAX_COLUMNS
        layout.styles[[row, column]] = style
      end
      formula, value, inline = parts.values_at("f", "v", "is")
      Package.check(value, MAIN, "v", attributes: TEXT_ATTRIBUTES, text: true) if value
      raise InvalidPackage, "conflicting cell values" if inline && value
      type = element["", "t"] || "n"
      # Programs that do not calculate write formulas without a value. Excel fills it in when it opens the file.
      type = "n" if formula && !value && !inline
      value = nil if formula && type == "n" && value&.text == ""
      raise InvalidPackage, "missing inline string" if type == "inlineStr" && !inline
      raise InvalidPackage, "unexpected inline string" if type != "inlineStr" && inline
      raise UnsupportedFeature, "inline formula is not supported" if formula && inline
      parsed = case type
      when "inlineStr" then text, markup = string_item(inline); text
      when "s"
        raise UnsupportedFeature, "formula with a shared string" if formula
        raise InvalidPackage, "invalid shared string" unless value&.text&.match?(/\A\d{1,9}\z/) && context.strings[value.text.to_i]
        text, markup = context.strings[value.text.to_i]
        context.spend(markup) if markup
        context.spend(text)
      when "str" then value ? unescape(value.text) : ""
      when "b" then {"1" => true, "0" => false}.fetch(value&.text) { raise InvalidPackage, "invalid boolean" }
      when "n" then value ? number(value.text) : nil
      when "e"
        raise InvalidPackage, "invalid error value" unless CellError::CODES.include?(value&.text)
        CellError.new(value.text)
      else raise UnsupportedFeature, "unsupported cell type: #{type}"
      end
      formula_shown = "=#{shown_formula(formula_text(formula, row, column, context, formulas))}" if formula
      book.set(name, row, column, parsed, formula: formula_shown)
      array = array_attributes(formula, reference, element["", "cm"], context)
      layout.arrays[[row, column]] = [formula_shown, *array] if array
      layout.strings[[row, column]] = [parsed, markup] if markup
    end

    # The range that an array formula fills, and the record that says whether Excel resizes it.
    def array_attributes(formula, reference, record, context)
      array = formula && formula["", "t"] == "array"
      raise UnsupportedFeature, "cell metadata without an array formula" if record && !array
      return unless array

      range = formula["", "ref"]
      raise InvalidPackage, "invalid array range" unless range&.match?(/\A#{reference}(?::[A-Z]{1,3}[1-9]\d{0,6})?\z/)
      raise InvalidPackage, "invalid array range" unless array_size(range).all?(&:positive?)
      raise InvalidPackage, "undefined cell metadata" unless record.nil? || (record.match?(/\A\d{1,9}\z/) && record.to_i.between?(1, context.records))
      [range, record]
    end

    def array_size(range)
      first, last = range.split(":").map { |cell| [cell[/\d+/].to_i, column_number(cell[/[A-Z]+/])] }
      (last || first).zip(first).map { |ending, start| ending - start + 1 }
    end

    def resize_array(layout, formula, row, column, rows, columns)
      shown, _range, record = layout.arrays[[row, column]]
      layout.arrays[[row, column]] = [formula, "#{reference(row, column)}:#{reference(row + rows - 1, column + columns - 1)}", shown == formula ? record : :dynamic]
    end

    # The number of records that cells can refer to, and the first one that marks a dynamic array.
    def metadata_records(bytes)
      lists = Package.xml(bytes).elements.to_h { |element| [element.name, element.elements] }
      type = lists.fetch("metadataTypes", []).index { |element| element["", "name"] == DYNAMIC_ARRAY }
      records = lists.fetch("cellMetadata", [])
      dynamic = type && records.index { |record| record.elements.any? { |element| element["", "t"] == (type + 1).to_s } }
      [records.length, dynamic && dynamic + 1]
    end

    # A shared formula is written once, in its first cell, and moved to the others.
    def formula_text(element, row, column, context, formulas)
      # Excel sets "ca" by itself on formulas such as =TODAY().
      Package.check(element, MAIN, "f", attributes: FORMULA_ATTRIBUTES, text: true)
      text = element.text
      kind = element["", "t"] || "normal"
      raise UnsupportedFeature, "unsupported formula type: #{kind}" unless %w[normal shared array].include?(kind)
      if kind == "shared"
        index = element["", "si"] or raise InvalidPackage, "shared formula has no index"
        if text.empty?
          first, first_row, first_column = formulas.fetch(index) { raise InvalidPackage, "shared formula is not defined" }
          return context.spend(move_formula(first, row - first_row, column - first_column))
        end
        raise InvalidPackage, "shared formula is too long" if text.length > MAX_FORMULA
        formulas[index] ||= [text, row, column]
      end
      raise InvalidPackage, "empty formula" if text.empty?
      text
    end

    # Text, quoted sheet names, and brackets come first because they can hold what looks like a cell.
    FORMULA_REFERENCE = /
      "[^"]*" | '[^']*' | \[[^\]]*\] |
      (?<![\p{L}\p{N}_.\\$]) (?:
        (?<c1>\$?[A-Z]{1,3})(?<r1>\$?[1-9]\d{0,6}) |
        (?<c2>\$?[A-Z]{1,3}):(?<c3>\$?[A-Z]{1,3}) |
        (?<r2>\$?[1-9]\d{0,6}):(?<r3>\$?[1-9]\d{0,6})
      ) (?![\p{L}\p{N}_.\\(!])
    /x

    # Functions newer than the file format. Excel reads them as unknown names without a prefix.
    NEW_FUNCTIONS = %w[
      ACOT ACOTH AGGREGATE ANCHORARRAY ARABIC ARRAYTOTEXT BASE BETA.DIST BETA.INV BINOM.DIST BINOM.DIST.RANGE BINOM.INV BITAND
      BYCOL BYROW ISOMITTED LAMBDA LET MAKEARRAY MAP REDUCE SCAN
      BITLSHIFT BITOR BITRSHIFT BITXOR CEILING.MATH CEILING.PRECISE CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT
      CHISQ.TEST CHOOSECOLS CHOOSEROWS COMBINA CONCAT CONFIDENCE.NORM CONFIDENCE.T COT COTH COVARIANCE.P COVARIANCE.S
      CSC CSCH DAYS DECIMAL DETECTLANGUAGE DROP ENCODEURL ERF.PRECISE ERFC.PRECISE EXPAND EXPON.DIST F.DIST F.DIST.RT
      F.INV F.INV.RT F.TEST FILTERXML FLOOR.MATH FLOOR.PRECISE FORECAST.ETS FORECAST.ETS.CONFINT
      FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT GAMMA GAMMA.DIST GAMMA.INV
      GAMMALN.PRECISE GAUSS GROUPBY HSTACK HYPGEOM.DIST IFNA IFS IMAGE IMCOSH IMCOT IMCSC IMCSCH IMPORTCSV IMPORTTEXT
      IMSEC IMSECH IMSINH IMTAN ISFORMULA ISOWEEKNUM LOGNORM.DIST LOGNORM.INV MAXIFS MINIFS MODE.MULT MODE.SNGL MUNIT
      NEGBINOM.DIST NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NUMBERVALUE PDURATION PERCENTILE.EXC PERCENTILE.INC
      PERCENTOF PERCENTRANK.EXC PERCENTRANK.INC PERMUTATIONA PHI PIVOTBY POISSON.DIST QUARTILE.EXC QUARTILE.INC
      QUERYSTRING RANDARRAY RANK.AVG RANK.EQ REGEXEXTRACT REGEXREPLACE REGEXTEST RRI SEC SECH SEQUENCE SHEET SHEETS
      SINGLE SKEW.P SORTBY STDEV.P STDEV.S STOCKHISTORY SWITCH T.DIST T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE
      TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TOCOL TOROW TRANSLATE TRIMRANGE UNICHAR UNICODE UNIQUE VALUETOTEXT VAR.P
      VAR.S VSTACK WEBSERVICE WEIBULL.DIST WRAPCOLS WRAPROWS XLOOKUP XMATCH XOR Z.TEST
    ].to_h { |name| [name, "_xlfn.#{name}"] }.merge("FILTER" => "_xlfn._xlws.FILTER", "SORT" => "_xlfn._xlws.SORT").freeze
    FUNCTION_NAME = /"[^"]*"|'[^']*'|\[[^\]]*\]|(?<![\p{L}\p{N}_.\\])[A-Za-z][A-Za-z0-9.]*(?=\()/ # Ignoring case makes this ten times slower.

    def prefix_functions(text) = text.gsub(FUNCTION_NAME) { |name| NEW_FUNCTIONS.fetch(name.upcase, name) }

    LAMBDA_CALL = /(?:LET|LAMBDA|BYROW|BYCOL|MAP|REDUCE|SCAN|MAKEARRAY|GROUPBY|PIVOTBY)\s*\(/i
    # Functions that Excel lets a formula pass by name, as in BYROW(A1:B9,SUM).
    PASSED_FUNCTIONS = %w[ARRAYTOTEXT AVERAGE CONCAT COUNT COUNTA MAX MEDIAN MIN MODE.SNGL PERCENTOF PRODUCT STDEV.P STDEV.S SUM VAR.P VAR.S].freeze
    FORMULA_PART = /
      "[^"]*" | '(?:[^']|'')*+' | \[[^\]]*\] | \{[^}]*\} | \s+ |
      (?<name>(?<![\p{L}\p{N}_.\\$!])[\p{L}_\\][\p{L}\p{N}_.\\]*+(?![!$])) | [\p{L}\p{N}_.\\$!]++ | .
    /mx
    OPTIONAL_PARAMETER = /\A\[\s*([\p{L}_\\][\p{L}\p{N}_.\\]*)\s*\]\z/
    Frame = Struct.new(:function, :index, :waiting, :names)

    # Files mark each use of a name that LET or LAMBDA defines.
    def name_parameters(text)
      return text unless text.match?(LAMBDA_CALL)

      parts = []
      text.scan(FORMULA_PART) { parts << [$&, !$~[:name].nil?] }
      known = Hash.new(0)
      frames = []
      before = nil
      parts.each_with_index.map do |(part, name), index|
        next part if part.match?(/\A\s/)

        frame = frames.last
        after = parts[index + 1]&.first
        after = parts[index + 2]&.first if after&.match?(/\A\s/)
        previous, before = before, part
        if part == "("
          frames << Frame.new(previous.to_s.upcase.delete_prefix("_XLFN."), 0, nil, [])
        elsif part == ")"
          frames.pop&.names&.each { |defined| known[defined] -= 1 }
        elsif part == "," && frame
          frame.index += 1
          if frame.waiting && frame.index.even? # The value of a LET name does not see the name.
            known[frame.waiting] += 1
            frame.names << frame.waiting
            frame.waiting = nil
          end
        end
        if after == "," && frame&.function == "LAMBDA" && ["(", ","].include?(previous) && (optional = part[OPTIONAL_PARAMETER, 1])
          known[optional.downcase] += 1
          frame.names << optional.downcase
          next "_xlop.#{optional}"
        end
        next part if !name || part.start_with?("_xl")

        if frame && (previous == "(" || previous == ",")
          if after == "," && frame.function == "LET" && frame.index.even?
            frame.waiting = part.downcase
            next "_xlpm.#{part}"
          elsif after == "," && frame.function == "LAMBDA"
            known[part.downcase] += 1
            frame.names << part.downcase
            next "_xlpm.#{part}"
          elsif (after == "," || after == ")") && known[part.downcase].zero? && PASSED_FUNCTIONS.include?(part.upcase) && LAMBDA_CALL.match?("#{frame.function}(")
            next "_xleta.#{part}"
          end
        end
        known[part.downcase].positive? ? "_xlpm.#{part}" : part
      end.join
    end

    def stored_formula(text) = prefix_functions(name_parameters(name_operators(text)))

    STORED_NAME = /"[^"]*" | '(?:[^']|'')*+' | \[[^\]]*\] | (?<prefix>(?<![\p{L}\p{N}_.\\$!])_xl(?:fn\.(?:_xlws\.)?|pm\.|eta\.|op\.(?<optional>[\p{L}\p{N}_.\\]+)))/x
    STORED_OPERATOR = /"[^"]*" | '(?:[^']|'')*+' | \[[^\]]*\] | _xlfn\.(?:SINGLE|ANCHORARRAY)\( | [()]/x

    # The formula as Excel shows it, if writing it gives the stored text again.
    def shown_formula(text)
      return text unless text.include?("_xl")

      closers = []
      shorter = text.gsub(STORED_OPERATOR) do |found|
        case found
        when "_xlfn.SINGLE(" then closers << ""; "@"
        when "_xlfn.ANCHORARRAY(" then closers << "#"; ""
        when "(" then closers << ")"; found
        when ")" then closers.pop || found
        else found
        end
      end
      [shorter, text].map { |formula| formula.gsub(STORED_NAME) { |found| $~[:optional] ? "[#{$~[:optional]}]" : $~[:prefix] ? "" : found } }
        .find { |formula| stored_formula(formula) == text } || text
    end

    SPILLED = /
      "[^"]*" | \[[^\]]*\] |
      (?<![\p{L}\p{N}_.\\$!]) (?<cell>(?:(?:'(?:[^']|'')++'|[\p{L}_][\p{L}\p{N}_.]*+)!)?\$?[\p{L}_\\][\p{L}\p{N}_.\\$]*+)\# |
      '(?:[^']|'')*+'
    /x
    IMPLICIT = /
      (?<operand>(?:'(?:[^']|'')++'!)?[\p{L}\p{N}_.\\$:!]++|\{[^}]*\}) (?<call>(?=\())? |
      "[^"]*" | '(?:[^']|'')*+' | \[[^\]]*\] | \s+ | .
    /mx

    # Files hold A1# and @A1:A9 as functions.
    def name_operators(text)
      return text unless text.match?(/[@#]/)

      name_implicit(text.gsub(SPILLED) { |found| $~[:cell] ? "ANCHORARRAY(#{$~[:cell]})" : found })
    end

    # One pass, because a file may nest these thousands of times.
    def name_implicit(text)
      open = 0 # Operators that still wait for the end of their operand.
      groups = []
      named = text.gsub(IMPLICIT) do |found|
        match = $~
        case found
        when "@" then open += 1; "SINGLE("
        when "(" then groups << open; open = 0; found
        when ")" then found + ")" * (groups.pop || 0)
        when /\A\s/ then found
        else
          next found if open.zero? || match[:call]
          return text unless match[:operand]

          closed = found + ")" * open
          open = 0
          closed
        end
      end
      open.zero? ? named : text
    end

    def move_formula(text, rows, columns)
      text.gsub(FORMULA_REFERENCE) do |found|
        match = Regexp.last_match
        cells = %w[c1 r1 c2 c3 r2 r3].filter_map { |name| [name, match[name]] if match[name] }
        next found if cells.empty? || cells.any? { |name, part| name.start_with?("c") && column_number(part.delete("$")) > Workbook::MAX_COLUMNS }

        moved = cells.map do |name, part|
          next part if part.start_with?("$")
          number = name.start_with?("c") ? column_number(part) + columns : part.to_i + rows
          break unless number.between?(1, name.start_with?("c") ? Workbook::MAX_COLUMNS : Workbook::MAX_ROWS)
          name.start_with?("c") ? column_name(number) : number
        end
        moved ? moved.join(match["c1"] ? "" : ":") : "#REF!"
      end
    end

    def number(text)
      raise InvalidPackage, "invalid number" unless text&.match?(/\A[+-]?(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?\z/)
      value = text.match?(/\A[+-]?\d+\z/) ? Integer(text, 10) : Float(text.sub(/\.(?!\d)/, "")) # Float("5.") fails before Ruby 3.4.
      raise InvalidPackage, "non-finite number" unless value.finite?
      value
    end

    def relationships_xml(relationships)
      root = REXML::Element.new("Relationships")
      root.add_attribute("xmlns", PKG_REL)
      relationships.each do |relationship|
        rel = root.add_element("Relationship")
        rel.add_attributes("Id" => relationship.id, "Type" => relationship.type, "Target" => relationship.target)
        rel.add_attribute("TargetMode", relationship.mode) if relationship.mode
      end
      Package.render(root)
    end

    def types_xml(types)
      root = REXML::Element.new("Types")
      root.add_attribute("xmlns", TYPES)
      root.add_element("Default").add_attributes("Extension" => "rels", "ContentType" => RELS_TYPE)
      types.each { |part, type| root.add_element("Override").add_attributes("PartName" => "/#{part}", "ContentType" => type) }
      Package.render(root)
    end

    def workbook_xml(names, source = Source.blank)
      xml = +"#{Package::DECLARATION}#{source.open}#{source.before}<sheets#{source.data}#{" xmlns:r='#{DOC_REL}'" unless source.open.include?(" xmlns:r='#{DOC_REL}'")}>"
      names.each_with_index do |name, index|
        state = source.layout(name).state
        xml << "<sheet r:id='rId#{index + 1}' name='#{Package.escape_attribute(name)}' sheetId='#{index + 1}'#{" state='#{Package.escape_attribute(state)}'" if state}/>"
      end
      xml << "</sheets>#{source.after}#{source.close}"
    end

    # Cells in order, with nil for a cell that only has a style and column 0 for a row that has settings.
    def sheet_entries(book, name, layout)
      cells = book.each_cell(name).to_a
      extra = layout.styles.keys.reject { |row, column| book.cell(name, row, column) }.map { |row, column| [row, column, nil] }
      extra.concat(layout.rows.keys.map { |row| [row, 0, nil] })
      extra.empty? ? cells : (cells + extra).sort_by { |row, column, _cell| row * (Workbook::MAX_COLUMNS + 1) + column }
    end

    def sheet_xml(book, name, dynamic)
      layout = (book.source || Source.blank).layout(name)
      xml = +"#{Package::DECLARATION}#{layout.open}#{layout.before}"
      layout.headers.each do |(row, column), header|
        raise UnsupportedFeature, "cannot change the header of a table: #{reference(row, column)}" unless book.cell(name, row, column) == header
      end
      previous = nil
      sheet_entries(book, name, layout).each do |row, column, cell|
        raise UnsupportedFeature, "xlsx formula must start with =" if cell&.formula && !cell.formula.start_with?("=")
        xml << (previous ? "</row>" : "<sheetData#{layout.data}>") << "<row r='#{row}'#{layout.rows[row]}>" if row != previous
        previous = row
        next if column.zero?

        style = layout.styles[[row, column]]
        attributes = "r='#{reference(row, column)}'#{" s='#{style}'" if style}"
        next xml << "<c #{attributes}/>" unless cell

        type = case cell.value
        when String then cell.formula ? " t='str'" : " t='inlineStr'"
        when TrueClass, FalseClass then " t='b'"
        when CellError then " t='e'"
        end
        shown, range, record = layout.arrays[[row, column]]
        range = record = nil unless shown == cell.formula
        record = dynamic if record == :dynamic
        xml << "<c #{attributes}#{type}#{" cm='#{record}'" if record}>"
        xml << "<f#{" t='array' ref='#{range}'" if range}>#{Package.escape(stored_formula(cell.formula.delete_prefix("=")))}</f>" if cell.formula
        case cell.value
        when String
          text = escape(cell.value)
          original, markup = layout.strings[[row, column]]
          if cell.formula
            xml << "<v>#{Package.escape(text)}</v>"
          elsif original == cell.value
            xml << "<is>#{markup}</is>"
          else
            xml << "<is><t#{" xml:space='preserve'" if whitespace_sensitive?(text)}>#{Package.escape(text)}</t></is>"
          end
        when TrueClass, FalseClass then xml << "<v>#{cell.value ? 1 : 0}</v>"
        when Numeric, CellError then xml << "<v>#{cell.value}</v>"
        end
        xml << "</c>"
      end
      xml << (previous ? "</row></sheetData>" : "<sheetData#{layout.data}/>") << layout.after << layout.close
    end

    # SpreadsheetML strings spell characters that XML would lose as _xHHHH_, so
    # text that already looks like one needs its underscore spelled that way.
    def escape(text) = text.gsub(/_(?=x\h{4}_)/, "_x005F_").gsub("\r", "_x000D_")

    def unescape(text) = text.gsub(/_x(\h{4})_/) { [Integer(Regexp.last_match(1), 16)].pack("U") }

    def reference(row, column) = "#{column_name(column)}#{row}"
    def column_number(letters) = letters.bytes.reduce(0) { |value, byte| value * 26 + byte - 64 }

    def column_name(column)
      letters = +""
      while column.positive?
        column, remainder = (column - 1).divmod(26)
        letters.prepend((65 + remainder).chr)
      end
      letters
    end

    def whitespace_sensitive?(text)
      text.match?(/\A\s|\s\z|[ \t]{2}|[\r\n\t]/)
    end
  end
end
