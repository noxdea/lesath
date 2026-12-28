# frozen_string_literal: true

require "cgi/escape"
require "tmpdir"
require "lesath"

RSpec.describe Lesath do
  def workbook
    Lesath::Workbook.new.tap do |book|
      book.add_sheet("Sales").add_sheet("Résumé")
      book.set("Sales", 1, 1, "Tea & Coffee")
      book.set("Sales", 2, 3, 12.5)
      book.set("Sales", 1_000, 5, false)
      book.set("Résumé", 1, 1, 42)
    end
  end

  %i[xlsx ods].each do |format|
    it "round-trips multiple sparse sheets in #{format}" do
      Dir.mktmpdir do |dir|
        path = File.join(dir, "book.#{format}")
        Lesath.write(workbook, path)
        restored = Lesath.read(path)
        expect(restored.sheet_names).to eq(["Sales", "Résumé"])
        expect(restored.cell("Sales", 1, 1).value).to eq("Tea & Coffee")
        expect(restored.cell("Sales", 2, 3).value).to eq(12.5)
        expect(restored.cell("Sales", 1_000, 5).value).to eq(false)
        expect(restored.cell("Résumé", 1, 1).value).to eq(42)
        expect { Lesath.write(workbook, path) }.to raise_error(Lesath::Error, /exists/)
      end
    end

    it "round-trips same-format formula text and cache in #{format}" do
      book = workbook
      expression = format == :xlsx ? "=SUM(C2:C2)" : "of:=SUM([.C2:.C2])"
      book.set("Résumé", 2, 1, 12.5, formula: expression)
      Dir.mktmpdir do |dir|
        path = File.join(dir, "formula.#{format}")
        Lesath.write(book, path)
        cell = Lesath.read(path).cell("Résumé", 2, 1)
        expect([cell.formula, cell.value]).to eq([expression, 12.5])
      end
    end
  end

  it "writes dates and number formats to a new workbook" do
    book = Lesath::Workbook.new.add_sheet("Data")
    dates = [Date.new(1900, 1, 1), Date.new(1900, 2, 28), Date.new(1900, 3, 1), Date.new(2026, 12, 25), Date.new(9999, 12, 31)]
    dates.each_with_index { |date, index| book.set("Data", index + 1, 1, date) }
    time = Time.new(2026, 12, 25, 23, 59, 59.5)
    book.set("Data", 1, 2, time).set("Data", 2, 2, DateTime.new(2026, 12, 25, 6)).set("Data", 3, 2, 1234.5, format: "#,##0.00").set("Data", 4, 2, 5, format: '"day" 0')
    book.set("Data", 5, 2, nil, format: "[h]:mm").set("Data", 6, 2, 60, format: "yyyy-mm-dd").set("Data", 7, 2, Date.new(2026, 1, 1), format: "d mmm")
    expect(dates.each_index.map { |index| book.cell("Data", index + 1, 1).value }).to eq([1, 59, 61, 46_381, 2_958_465])

    Dir.mktmpdir do |dir|
      path = File.join(dir, "dates.xlsx")
      copy = Lesath.read(Lesath.write(book, path))
      expect(dates.each_index.map { |index| copy.date("Data", index + 1, 1) }).to eq(dates)
      expect((1..7).map { |row| copy.date("Data", row, 2) }).to eq([time, Time.new(2026, 12, 25, 6), nil, nil, nil, nil, Date.new(2026, 1, 1)])
      expect((1..7).map { |row| copy.number_format("Data", row, 2) }).to eq(["yyyy-mm-dd hh:mm:ss", "yyyy-mm-dd hh:mm:ss", "#,##0.00", '"day" 0', "[h]:mm", "yyyy-mm-dd", "d mmm"])
      expect(Lesath::Package.read(path)["xl/styles.xml"].scan("<xf").length).to eq(8)
      expect { Lesath.write(book, File.join(dir, "dates.ods")) }.to raise_error(Lesath::UnsupportedFeature, /formatting/)
      again = File.join(dir, "again.xlsx")
      Lesath.write(copy.set("Data", 1, 1, Date.new(2000, 1, 1)), again)
      expect(Lesath::Package.read(again)["xl/styles.xml"]).to eq(Lesath::Package.read(path)["xl/styles.xml"])
    end
    [Date.new(1899, 12, 31), Date.new(10_000, 1, 1)].each { |date| expect { book.set("Data", 1, 1, date) }.to raise_error(Lesath::Error, /range/) }
    ["", "0" * 256, 1, "\u0001"].each { |format| expect { book.set("Data", 9, 9, 1, format:) }.to raise_error(Lesath::Error) }
    expect([book.cell("Data", 9, 9), book.cell("Data", 1, 1).value]).to eq([nil, 1])
  end

  it "writes formulas that fill several cells" do
    book = Lesath::Workbook.new.add_sheet("S").add_sheet("T")
    book.set("S", 1, 3, 1, formula: "=SORT(A1:A2)", array: [2, 1]).set("S", 2, 3, 2).set("S", 5, 28, 6, formula: "=SUM(A1:A2*2)", array: [1, 1])
    book.set("S", 9, 1, 1, formula: "=A1").set("T", 1, 1, 1, formula: "=SEQUENCE(1,2)", array: [1, 2]).set("T", 1, 1, 1, formula: "=SEQUENCE(1,3)", array: [1, 3])
    Dir.mktmpdir do |dir|
      path = File.join(dir, "arrays.xlsx")
      copy = Lesath.read(Lesath.write(book, path))
      parts = Lesath::Package.read(path)
      expect(parts["xl/worksheets/sheet1.xml"]).to include("<c r='C1' cm='1'><f t='array' ref='C1:C2'>_xlfn._xlws.SORT(A1:A2)</f><v>1</v></c>", "<c r='AB5' cm='1'><f t='array' ref='AB5:AB5'>")
      expect(copy.each_cell("S").map { |row, column, _cell| copy.array_size("S", row, column) }).to eq([[2, 1], nil, [1, 1], nil])
      expect(copy.array_size("T", 1, 1)).to eq([1, 3])
      copy.set("S", 1, 3, 1, formula: "=SORT(A1:A2)", array: [3, 1]).set("S", 5, 28, 6, formula: "=SUM(A1:A2)")
      again = File.join(dir, "again.xlsx")
      expect(Lesath.read(Lesath.write(copy, again)).then { |last| [last.array_size("S", 1, 3), last.array_size("S", 5, 28)] }).to eq([[3, 1], nil])
      expect(Lesath::Package.read(again)["xl/metadata.xml"]).to eq(parts["xl/metadata.xml"])
      expect { Lesath.write(book, File.join(dir, "arrays.ods")) }.to raise_error(Lesath::UnsupportedFeature)
    end
    [[0, 1], [1, Lesath::Workbook::MAX_COLUMNS], [1.5, 1], 2, [1]].each { |size| expect { book.set("S", 1, 3, 1, formula: "=B1", array: size) }.to raise_error(Lesath::Error, /array/) }
    expect { book.set("S", 1, 3, 1, array: [1, 1]) }.to raise_error(Lesath::Error, /formula/)
    expect(book.cell("S", 1, 3).formula).to eq("=SORT(A1:A2)")
  end

  it "defines names for the workbook and for one sheet" do
    book = Lesath::Workbook.new.add_sheet("S").add_sheet("T")
    expect(book.defined_names).to eq({})
    book.define_name("Rate", "=S!$A$1").define_name("Twice", "=LAMBDA(x,x*2)").define_name("_xlnm.Print_Area", "=T!$A$1:$B$2", sheet: "T").define_name("rate", "=S!$A$2").define_name("Gone", "=1").define_name("gone", nil)
    Dir.mktmpdir do |dir|
      path = File.join(dir, "names.xlsx")
      copy = Lesath.read(Lesath.write(book, path))
      expect([copy.defined_names, copy.defined_names("S"), copy.defined_names("T")]).to eq([{ "Twice" => "=LAMBDA(x,x*2)", "rate" => "=S!$A$2" }, {}, { "_xlnm.Print_Area" => "=T!$A$1:$B$2" }])
      expect(Lesath::Package.read(path)["xl/workbook.xml"]).to include("</sheets><definedNames><definedName name='Twice'>_xlfn.LAMBDA(_xlpm.x,_xlpm.x*2)</definedName>", "<definedName name='_xlnm.Print_Area' localSheetId='1'>", "</definedNames><calcPr ")
      %w[Twice rate].each { |name| copy.define_name(name, nil) }
      copy.define_name("_xlnm.Print_Area", nil, sheet: "T")
      Lesath.write(copy, again = File.join(dir, "again.xlsx"))
      expect(Lesath::Package.read(again)["xl/workbook.xml"]).not_to include("definedName")
    end
    ["", "1a", "a b", "A1", "TAX2024", "xfd1", "R1C1", "c", "x" * 256].each { |name| expect { book.define_name(name, "=1") }.to raise_error(Lesath::Error, /name/), name }
    %w[XFE1 RATE1 R1C1x été _a].each { |name| book.define_name(name, "=1") }
    ["1", "=", 1].each { |formula| expect { book.define_name("ok", formula) }.to raise_error(Lesath::Error, /formula/) }
    expect { book.define_name("ok", "=1", sheet: "U") }.to raise_error(Lesath::Error, /unknown sheet/)
  end

  it "writes newer functions with the prefix that Excel needs" do
    formulas = {
      '=XLOOKUP(A1,B:B,C:C)+sum(ifs(A1>1,2))' => '=_xlfn.XLOOKUP(A1,B:B,C:C)+sum(_xlfn.IFS(A1>1,2))',
      '=SORT(FILTER(A1:A3,B1:B3))' => '=_xlfn._xlws.SORT(_xlfn._xlws.FILTER(A1:A3,B1:B3))',
      '="IFS("&\'IFS(1)\'!A1&T[IFS(1)]&MY.IFS(1)&XOR' => '="IFS("&\'IFS(1)\'!A1&T[IFS(1)]&MY.IFS(1)&XOR',
      '=SUM(A1#)+ROWS(\'My #1\'!$B$2#)&"A1#@B1"' => '=SUM(_xlfn.ANCHORARRAY(A1))+ROWS(_xlfn.ANCHORARRAY(\'My #1\'!$B$2))&"A1#@B1"',
      '=@A1:A3+@INDEX(@B1:B3,(1+1))-SUM(@C1#,T[@x],T[[#This Row],[y]])' =>
        '=_xlfn.SINGLE(A1:A3)+_xlfn.SINGLE(INDEX(_xlfn.SINGLE(B1:B3),(1+1)))-SUM(_xlfn.SINGLE(_xlfn.ANCHORARRAY(C1)),T[@x],T[[#This Row],[y]])',
      '=IF(A1=#N/A,#REF!,@(A1:A3))' => '=IF(A1=#N/A,#REF!,_xlfn.SINGLE((A1:A3)))',
      '=_xlfn.CONCAT(A1)&_xlfn.LET(_xlpm.x,1,_xlpm.x)' => '=_xlfn.CONCAT(A1)&_xlfn.LET(_xlpm.x,1,_xlpm.x)',
      '=NORM.DIST(1,2,3,TRUE)-NORMDIST(1,2,3,TRUE)' => '=_xlfn.NORM.DIST(1,2,3,TRUE)-NORMDIST(1,2,3,TRUE)',
      '=LET(x, x+1, y,{1,2}, X*y&"x")+x' => '=_xlfn.LET(_xlpm.x, x+1, _xlpm.y,{1,2}, _xlpm.X*_xlpm.y&"x")+x',
      '=LAMBDA(f,n,f(n,\'n\'!A1,n!B1,T[n]))(LAMBDA(a,b,a),2)+n' =>
        '=_xlfn.LAMBDA(_xlpm.f,_xlpm.n,_xlpm.f(_xlpm.n,\'n\'!A1,n!B1,T[n]))(_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a),2)+n',
      '=LAMBDA(x,[y],IF(ISOMITTED(y),x,T[y]))(1)+y' =>
        '=_xlfn.LAMBDA(_xlpm.x,_xlop.y,IF(_xlfn.ISOMITTED(_xlpm.y),_xlpm.x,T[y]))(1)+y',
      '=SUM(BYROW(A1:B9,SUM))+REDUCE(0,A1:A9,TAX)+SUM(max,1)' => '=SUM(_xlfn.BYROW(A1:B9,_xleta.SUM))+_xlfn.REDUCE(0,A1:A9,TAX)+SUM(max,1)'
    }
    Dir.mktmpdir do |dir|
      book = Lesath::Workbook.new.add_sheet("S")
      formulas.each_key.with_index(1) { |formula, row| book.set("S", row, 1, 1, formula: formula) }
      2.times do |pass|
        path = File.join(dir, "functions-#{pass}.xlsx")
        Lesath.write(book, path)
        xml = Zip::File.open(path) { |zip| zip.read("xl/worksheets/sheet1.xml").force_encoding("UTF-8") }
        expect(xml.scan(%r{<f>(.*?)</f>}m).map { |(text)| "=#{CGI.unescapeHTML(text)}" }).to eq(formulas.values)
        book = Lesath.read(path)
        expect(book.each_cell("S").map { |_row, _column, cell| cell.formula }).to eq(formulas.keys.map { |formula| formula.gsub(/_xl(?:fn|pm)\./, "").sub("ifs", "IFS") })
      end
    end
  end

  it "rejects cross-format formula export" do
    Dir.mktmpdir do |dir|
      book = workbook
      book.set("Sales", 3, 1, 1, formula: "=C2+1")
      xlsx = File.join(dir, "book.xlsx")
      Lesath.write(book, xlsx)
      expect { Lesath.write(Lesath.read(xlsx), File.join(dir, "book.ods")) }.to raise_error(Lesath::UnsupportedFeature)
    end
  end

  it "writes the required uncompressed first ODS mimetype entry" do
    Dir.mktmpdir do |dir|
      path = File.join(dir, "book.ods")
      Lesath.write(workbook, path)
      Zip::File.open(path) do |zip|
        expect(zip.entries.first.name).to eq("mimetype")
        expect(zip.entries.first.compression_method).to eq(Zip::Entry::STORED)
      end
    end
  end

  it "rejects unknown ZIP parts rather than losing them" do
    Dir.mktmpdir do |dir|
      source = File.join(dir, "source.xlsx")
      Lesath.write(workbook, source)
      Zip::File.open(source) { |zip| zip.get_output_stream("xl/drawings/drawing1.xml") { |io| io.write("<drawing/>") } }
      expect { Lesath.read(source) }.to raise_error(Lesath::UnsupportedFeature, /parts/)
    end
  end

  it "rejects XML DTDs" do
    expect { Lesath::Package.xml('<!DOCTYPE a [<!ENTITY x "bad">]><a/>') }.to raise_error(Lesath::InvalidPackage, /DTD/)
  end

  it "rejects unsupported cell styles before returning an imported workbook" do
    Dir.mktmpdir do |dir|
      path = File.join(dir, "styled.xlsx")
      Lesath.write(workbook, path)
      Zip::File.open(path) do |zip|
        entry = zip.find_entry("xl/worksheets/sheet1.xml")
        xml = entry.get_input_stream { |input| input.read }.sub("r='A1'", "r='A1' s='1'")
        zip.get_output_stream(entry.name) { |stream| stream.write(xml) }
      end
      expect { Lesath.read(path) }.to raise_error(Lesath::UnsupportedFeature, /style/)
    end
  end

  it "rejects invalid XML characters in outgoing values" do
    expect { workbook.set("Sales", 3, 1, "bad\0value") }.to raise_error(Lesath::Error, /XML/)
  end

  it "rejects conflicting ODS value attributes" do
    Dir.mktmpdir do |dir|
      path = File.join(dir, "conflict.ods")
      Lesath.write(workbook, path)
      Zip::File.open(path) do |zip|
        entry = zip.find_entry("content.xml")
        xml = entry.get_input_stream { |input| input.read }.sub("office:value='12.5'", "office:value='12.5' office:string-value='lost'")
        zip.get_output_stream(entry.name) { |stream| stream.write(xml) }
      end
      expect { Lesath.read(path) }.to raise_error(Lesath::UnsupportedFeature, /conflicting/)
    end
  end

  it "rejects duplicate and split XLSX cell content instead of losing it" do
    Dir.mktmpdir do |dir|
      path = File.join(dir, "book.xlsx")
      book = Lesath::Workbook.new.add_sheet("S")
      book.set("S", 1, 1, "foo")
      Lesath.write(book, path)
      Zip::File.open(path) do |zip|
        entry = zip.find_entry("xl/worksheets/sheet1.xml")
        xml = entry.get_input_stream { |input| input.read }.sub("</is>", "</is><is><t>lost</t></is>")
        zip.get_output_stream(entry.name) { |stream| stream.write(xml) }
      end
      expect { Lesath.read(path) }.to raise_error(Lesath::InvalidPackage, /duplicate/)
      Zip::File.open(path) do |zip|
        entry = zip.find_entry("xl/worksheets/sheet1.xml")
        xml = entry.get_input_stream { |input| input.read }.sub("<t>foo</t>", "<t>foo<![CDATA[bar]]>baz</t>")
          .sub("<is><t>lost</t></is>", "")
        zip.get_output_stream(entry.name) { |stream| stream.write(xml) }
      end
      expect { Lesath.read(path) }.to raise_error(Lesath::UnsupportedFeature, /CDATA/)
    end
  end

  it "reads XLSX formulas that were not calculated" do
    formulas = Lesath::Workbook.new.add_sheet("S").set("S", 1, 1, 1, formula: "=A9").set("S", 1, 2, 2, formula: "=B9").set("S", 1, 3, 3, formula: "=C9")
    book = rewrite(:xlsx, "xl/worksheets/sheet1.xml", formulas) { |xml| xml.sub("<v>1</v>", "<v/>").sub("<v>2</v>", "<v></v>").sub("<v>3</v>", "") }
    expect(book.each_cell("S").map { |_row, _column, cell| [cell.value, cell.formula] }).to eq([[nil, "=A9"], [nil, "=B9"], [nil, "=C9"]])
    again = rewrite(:xlsx, "xl/worksheets/sheet1.xml", book) { |xml| xml.sub("<c r='A1'>", "<c r='A1' t='str'>") }
    expect(again.cell("S", 1, 1).to_h).to eq({ value: nil, formula: "=A9" })
    expect { rewrite(:xlsx, "xl/worksheets/sheet1.xml", Lesath::Workbook.new.add_sheet("S").set("S", 1, 1, 1)) { |xml| xml.sub("<v>1</v>", "<v/>") } }.to raise_error(Lesath::InvalidPackage)
  end

  %i[xlsx ods].each do |format|
    it "round-trips text that #{format} has to encode" do
      texts = [" a  b ", "   ", "a\tb\n c", "\n\n", "tail\t ", "", "_x0041_ & _x005F_", "\u{1F600}", "&#10;<x>\"'"]
      texts += ["a\r\nb", "\r"] if format == :xlsx
      book = Lesath::Workbook.new.add_sheet("Tab\tand\nline x'y")
      name = book.sheet_names.first
      texts.each_with_index do |text, index|
        book.set(name, index + 1, 1, text)
        book.set(name, index + 1, 2, text, formula: format == :xlsx ? "=\"#{text}\"" : "of:=\"#{text}\"")
      end
      Dir.mktmpdir do |dir|
        path = File.join(dir, "book.#{format}")
        Lesath.write(book, path)
        restored = Lesath.read(path)
        expect(restored.sheet_names).to eq([name])
        expect(restored.each_cell(name).to_a).to eq(book.each_cell(name).to_a)
      end
    end
  end

  it "writes the markup other applications need to show whitespace and escapes" do
    Dir.mktmpdir do |dir|
      book = Lesath::Workbook.new.add_sheet("S")
      book.set("S", 1, 1, " a  b\n_x0041_")
      Lesath.write(book, File.join(dir, "book.xlsx"))
      Lesath.write(book, File.join(dir, "book.ods"))
      expect(Lesath::Package.read(File.join(dir, "book.xlsx")).fetch("xl/worksheets/sheet1.xml"))
        .to include("<t xml:space='preserve'> a  b\n_x005F_x0041_</t>")
      expect(Lesath::Package.read(File.join(dir, "book.ods")).fetch("content.xml"))
        .to include("office:string-value=' a  b&#10;_x0041_'", "<text:p><text:s text:c='1'/>a<text:s text:c='2'/>b<text:line-break/>_x0041_</text:p>")
    end
  end

  def rewrite(format, part, book = Lesath::Workbook.new.add_sheet("S").set("S", 1, 1, "foo"))
    Dir.mktmpdir do |dir|
      source = File.join(dir, "source.#{format}")
      edited = File.join(dir, "edited.#{format}")
      Lesath.write(book, source)
      parts = Lesath::Package.read(source)
      parts[part] = yield(parts.fetch(part).dup.force_encoding(Encoding::UTF_8))
      Zip::OutputStream.open(edited) do |zip|
        parts.compact.each do |name, bytes|
          zip.put_next_entry(name)
          zip.write(bytes)
        end
      end
      Lesath.read(edited)
    end
  end

  it "bounds and validates ODS whitespace markup" do
    text = ->(markup) do
      rewrite(:ods, "content.xml") { |xml| xml.sub(" office:string-value='foo'", "").sub("<text:p>foo<", "<text:p>#{markup}<") }.cell("S", 1, 1).value
    end
    expect(text.call("a <text:s text:c=\"2\"/>b<text:s/>")).to eq("a   b ")
    expect { text.call("<text:s text:c='9999999'/>") }.to raise_error(Lesath::Error, /32767/)
    expect { text.call("<text:s text:c='30000'/>" * 2) }.to raise_error(Lesath::Error, /32767/)
    expect { text.call("a <text:s/> b") }.to raise_error(Lesath::UnsupportedFeature, /whitespace/)
    expect { text.call("a<text:span>b</text:span>") }.to raise_error(Lesath::UnsupportedFeature, /span/)
    expect { text.call("<text:tab>b</text:tab>") }.to raise_error(Lesath::UnsupportedFeature)
  end

  it "reads numbers with a bare decimal point on every supported Ruby" do
    values = {"5." => 5.0, "-1.e3" => -1000.0, ".5" => 0.5, "1.25" => 1.25}.map do |text, expected|
      book = rewrite(:xlsx, "xl/worksheets/sheet1.xml", Lesath::Workbook.new.add_sheet("S").set("S", 1, 1, 7)) { |xml| xml.sub("<v>7<", "<v>#{text}<") }
      [book.cell("S", 1, 1).value, expected]
    end
    expect(values.map(&:first)).to eq(values.map(&:last))
  end

  it "reads the same content whichever namespace prefixes a package uses" do
    formulas = Lesath::Workbook.new.add_sheet("S").set("S", 1, 1, 5, formula: "=2+3")
    prefixed = rewrite(:xlsx, "xl/worksheets/sheet1.xml", formulas) { |xml| xml.gsub(/<(\/?)(?=[a-z])/, '<\\1x:').sub("xmlns=", "xmlns:x=") }
    expect(prefixed.cell("S", 1, 1)).to eq(Lesath::Cell.new(value: 5, formula: "=2+3"))
    renamed = rewrite(:xlsx, "xl/workbook.xml") { |xml| xml.sub("xmlns:r=", "xmlns:rel=").gsub("r:id=", "rel:id=") }
    expect(renamed.cell("S", 1, 1).value).to eq("foo")
    formulas = Lesath::Workbook.new.add_sheet("S").set("S", 1, 1, 5, formula: "of:=2+3")
    ods = rewrite(:ods, "content.xml", formulas) { |xml| xml.gsub(/(?<=[ <\/:])table:(?=[a-z-]+[ =>\/])/, "t:").sub("xmlns:table=", "xmlns:t=") }
    expect(ods.cell("S", 1, 1)).to eq(Lesath::Cell.new(value: 5, formula: "of:=2+3"))
  end

  it "rejects malformed XML instead of guessing its content" do
    sheet = "xl/worksheets/sheet1.xml"
    {
      "an undefined entity" => ->(xml) { xml.sub("foo", "&bar;") },
      "a forbidden character reference" => ->(xml) { xml.sub("foo", "&#1;") },
      "an unclosed root" => ->(xml) { xml.sub("</worksheet>", "") },
      "a second root" => ->(xml) { "#{xml}<worksheet/>" },
      "an empty part" => ->(_xml) { "" },
      "a UTF-16 DTD" => ->(xml) { "\uFEFF#{xml.sub("UTF-8", "UTF-16").sub("<worksheet", "<!DOCTYPE a []><worksheet")}".encode("UTF-16LE").b }
    }.each do |label, edit|
      expect { rewrite(:xlsx, sheet, &edit) }.to raise_error(Lesath::InvalidPackage), label
    end
    expect(rewrite(:xlsx, sheet) { |xml| "\uFEFF#{xml.sub("UTF-8", "UTF-16")}".encode("UTF-16BE").b }.cell("S", 1, 1).value).to eq("foo")
    expect { rewrite(:xlsx, "[Content_Types].xml") { nil } }.to raise_error(Lesath::InvalidPackage, /content types/)
    expect { workbook.set("Sales", 1, 1, "\uFFFE") }.to raise_error(Lesath::Error, /XML/)
  end

  it "rejects a package whose bytes do not match their checksum" do
    Dir.mktmpdir do |dir|
      path = File.join(dir, "book.ods")
      Lesath.write(workbook, path)
      File.binwrite(path, File.binread(path).sub("application/vnd.oasis", "application/vnd.oasys"))
      expect { Lesath.read(path) }.to raise_error(Lesath::InvalidPackage, /corrupt|CRC/) # RubyZip checks it from 3.10 on
    end
  end

  it "publishes without hard links and with the caller's file permissions" do
    Dir.mktmpdir do |dir|
      path = File.join(dir, "book.xlsx")
      Lesath.write(workbook, path)
      File.write(File.join(dir, "plain"), "")
      expect(File.stat(path).mode).to eq(File.stat(File.join(dir, "plain")).mode)

      allow(File).to receive(:link).and_raise(Errno::ENOTSUP)
      copy = File.join(dir, "copy.xlsx")
      Lesath.write(workbook, copy)
      expect(Lesath.read(copy).cell("Sales", 2, 3).value).to eq(12.5)
      expect { Lesath.write(workbook, copy) }.to raise_error(Lesath::Error, /exists/)
    end
  end

  it "rejects split ODS text and whitespace that would display differently" do
    Dir.mktmpdir do |dir|
      path = File.join(dir, "book.ods")
      book = Lesath::Workbook.new.add_sheet("S")
      book.set("S", 1, 1, "foo")
      Lesath.write(book, path)
      Zip::File.open(path) do |zip|
        entry = zip.find_entry("content.xml")
        xml = entry.get_input_stream { |input| input.read }.sub("<text:p>foo</text:p>", "<text:p>foo<![CDATA[bar]]>baz</text:p>")
        zip.get_output_stream(entry.name) { |stream| stream.write(xml) }
      end
      expect { Lesath.read(path) }.to raise_error(Lesath::UnsupportedFeature, /CDATA/)
      Zip::File.open(path) do |zip|
        entry = zip.find_entry("content.xml")
        xml = entry.get_input_stream { |input| input.read }.sub("<text:p>foo<![CDATA[bar]]>baz</text:p>", "<text:p> foo </text:p>")
          .sub("office:string-value='foo'", "office:string-value=' foo '")
        zip.get_output_stream(entry.name) { |stream| stream.write(xml) }
      end
      expect { Lesath.read(path) }.to raise_error(Lesath::UnsupportedFeature, /whitespace/)
    end
  end

  it "freezes stored text and refuses to write an unreadable package" do
    book = Lesath::Workbook.new.add_sheet("S")
    book.set("S", 1, 1, "safe")
    expect { book.cell("S", 1, 1).value.replace("bad\0value") }.to raise_error(FrozenError)
    expect { book.sheet_names.first.replace("Broken") }.to raise_error(FrozenError)
    expect { book.set("S", 1, 2, "x" * 32_768) }.to raise_error(Lesath::Error, /32767/)

    Dir.mktmpdir do |dir|
      path = File.join(dir, "large.xlsx")
      expect { Lesath::Package.write({"part" => "x" * 2_000_000}, path) }
        .to raise_error(Lesath::InvalidPackage, /compression/)
      expect(File.exist?(path)).to be(false)
    end
  end

  it "uses exclusive output creation on platforms without reliable hard links" do
    Dir.mktmpdir do |dir|
      path = File.join(dir, "book.xlsx")
      book = Lesath::Workbook.new.add_sheet("S")
      book.set("S", 1, 1, "safe")
      allow(Gem).to receive(:win_platform?).and_return(true)

      Lesath.write(book, path)
      expect(Lesath.read(path).cell("S", 1, 1).value).to eq("safe")
      expect { Lesath.write(book, path) }.to raise_error(Lesath::Error, /exists/)
      expect(Lesath.read(path).cell("S", 1, 1).value).to eq("safe")
    end
  end

  describe "XLSX files that Excel saved" do
    main = Lesath::XLSX::MAIN
    rel = Lesath::XLSX::DOC_REL
    spreadsheet = "application/vnd.openxmlformats-officedocument.spreadsheetml"
    declaration = %(<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n)

    let(:parts) do
      {
        "[Content_Types].xml" => %(#{declaration}<Types xmlns="#{Lesath::XLSX::TYPES}"><Default Extension="bin" ContentType="#{spreadsheet}.printerSettings"/><Default Extension="rels" ContentType="#{Lesath::XLSX::RELS_TYPE}"/><Default Extension="xml" ContentType="application/xml"/>) +
          { "xl/workbook.xml" => "#{spreadsheet}.sheet.main+xml", "xl/worksheets/sheet1.xml" => "#{spreadsheet}.worksheet+xml", "xl/worksheets/sheet2.xml" => "#{spreadsheet}.worksheet+xml",
            "xl/theme/theme1.xml" => "application/vnd.openxmlformats-officedocument.theme+xml", "xl/styles.xml" => "#{spreadsheet}.styles+xml", "xl/sharedStrings.xml" => "#{spreadsheet}.sharedStrings+xml",
            "xl/calcChain.xml" => "#{spreadsheet}.calcChain+xml", "docProps/core.xml" => "application/vnd.openxmlformats-package.core-properties+xml" }.map { |part, type| %(<Override PartName="/#{part}" ContentType="#{type}"/>) }.join + "</Types>",
        "_rels/.rels" => relationships(["rId2", "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties", "docProps/core.xml"], ["rId1", "#{rel}/officeDocument", "xl/workbook.xml"]),
        "xl/_rels/workbook.xml.rels" => relationships(["rId3", "#{rel}/theme", "theme/theme1.xml"], ["rId2", "#{rel}/worksheet", "worksheets/sheet2.xml"], ["rId1", "#{rel}/worksheet", "/xl/worksheets/sheet1.xml"],
                                                      ["rId6", "#{rel}/calcChain", "calcChain.xml"], ["rId5", "#{rel}/sharedStrings", "sharedStrings.xml"], ["rId4", "#{rel}/styles", "styles.xml"]),
        "docProps/core.xml" => %(#{declaration}<cp:coreProperties xmlns:cp="urn:cp"><cp:lastModifiedBy>Amy</cp:lastModifiedBy></cp:coreProperties>),
        "xl/theme/theme1.xml" => %(#{declaration}<a:theme xmlns:a="urn:a" name="Office"/>),
        "xl/calcChain.xml" => %(<calcChain xmlns="#{main}"><c r="C2" i="1"/></calcChain>),
        "xl/styles.xml" => %(<styleSheet xmlns="#{main}"><numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy\\-mm\\-dd"/></numFmts><fonts count="1"><font><b/></font></fonts><cellXfs count="4"><xf numFmtId="0"/><xf numFmtId="14" applyNumberFormat="1"/><xf numFmtId="164"/><xf numFmtId="31"/></cellXfs></styleSheet>),
        "xl/sharedStrings.xml" => %(<sst xmlns="#{main}" count="4" uniqueCount="4"><si><t>Date</t></si><si><t>two  spaces</t><phoneticPr fontId="1"/></si><si><r><rPr><b/></rPr><t xml:space="preserve">bold </t></r><r><t>&amp; plain</t></r></si><si><t>東京</t><rPh sb="0" eb="2"><t>トウキョウ</t></rPh></si></sst>),
        "xl/workbook.xml" => %(<workbook xmlns="#{main}" xmlns:r="#{rel}" xmlns:mc="urn:mc" xmlns:x15="urn:x15" mc:Ignorable="x15"><fileVersion appName="xl"/><workbookPr date1904="1"/><bookViews><workbookView activeTab="1"/></bookViews><sheets><sheet name="Data" sheetId="1" r:id="rId1"/><sheet name="Notes" sheetId="7" state="hidden" r:id="rId2"/></sheets><definedNames><definedName name="rate">Data!$B$2</definedName></definedNames><calcPr calcId="191029"/><extLst><ext uri="{1}" xmlns:x15="urn:x15"><x15:thing/></ext></extLst></workbook>),
        "xl/worksheets/sheet1.xml" => %(<worksheet xmlns="#{main}" xmlns:r="#{rel}" xmlns:mc="urn:mc" xmlns:x14ac="urn:x14ac" mc:Ignorable="x14ac"><dimension ref="A1:D4"/><sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" state="frozen"/></sheetView></sheetViews><sheetFormatPr defaultRowHeight="15" x14ac:dyDescent="0.25"/><cols><col min="1" max="1" width="24.5" customWidth="1"/></cols>
          <sheetData><row r="1" spans="1:4" ht="30" customHeight="1" x14ac:dyDescent="0.25"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c><c r="D1" t="s"><v>3</v></c></row>
          <row r="2"><c r="A2" s="1"><v>45000</v></c><c r="B2" s="2"><v>45001.5</v></c><c r="C2"><f t="shared" ref="C2:C4" si="0">$B2+A$1&amp;"B2"</f><v>1</v></c><c r="D2" s="3"/></row>
          <row r="3"><c r="C3"><f t="shared" si="0"/><v>2</v></c><c r="D3"><f ca="1">TODAY()</f><v>3</v></c></row><row r="4" hidden="1"/><row r="5"><c r="C5" t="e"><f>1/0</f><v>#DIV/0!</v></c></row></sheetData>
          <mergeCells count="1"><mergeCell ref="A6:B7"/></mergeCells><hyperlinks><hyperlink ref="A1" r:id="rId2"/></hyperlinks><pageSetup orientation="landscape" r:id="rId1"/></worksheet>),
        "xl/worksheets/sheet2.xml" => %(<worksheet xmlns="#{main}"><sheetData/></worksheet>),
        "xl/worksheets/_rels/sheet1.xml.rels" => relationships(["rId1", "#{rel}/printerSettings", "../printerSettings/printerSettings1.bin"], ["rId2", "#{rel}/hyperlink", "https://example.com/a?b&amp;c", "External"]),
        "xl/printerSettings/printerSettings1.bin" => "\x00\xFFprinter".b
      }
    end

    def relationships(*entries)
      list = entries.map { |id, type, target, mode| %(<Relationship Id="#{id}" Type="#{type}" Target="#{target}"#{%( TargetMode="#{mode}") if mode}/>) }
      %(<Relationships xmlns="#{Lesath::XLSX::PKG_REL}">#{list.join}</Relationships>)
    end

    def open_parts(parts)
      Dir.mktmpdir do |dir|
        path = File.join(dir, "book.xlsx")
        Lesath::Package.write(parts, path)
        yield Lesath.read(path), dir
      end
    end

    def saved(parts)
      open_parts(parts) do |book, dir|
        yield book if block_given?
        path = File.join(dir, "saved.xlsx")
        Lesath.write(book, path)
        [Lesath::Package.read(path).transform_values { |bytes| bytes.dup.force_encoding("UTF-8") }, Lesath.read(path)]
      end
    end

    it "reads cells, shared formulas, errors, and number formats" do
      open_parts(parts) do |book|
        expect(book.sheet_names).to eq(%w[Data Notes])
        expect((1..4).map { |column| book.cell("Data", 1, column).value }).to eq(["Date", "two  spaces", "bold & plain", "東京"])
        expect([2, 3, 5].map { |row| book.cell("Data", row, 3).formula }).to eq(['=$B2+A$1&"B2"', '=$B3+A$1&"B2"', "=1/0"])
        expect(book.cell("Data", 5, 3).value).to eq(Lesath::CellError.new("#DIV/0!"))
        expect([[1, 1], [2, 1], [2, 2], [2, 4]].map { |row, column| book.number_format("Data", row, column) }).to eq(["General", "mm-dd-yy", "yyyy\\-mm\\-dd", nil])
        expect(book.date1904?).to be(true)
        expect(book.cell("Data", 2, 4)).to be_nil
        expect(book.cell_count).to eq(10)
        expect { book.number_format("Other", 1, 1) }.to raise_error(Lesath::Error, /unknown sheet/)
      end
    end

    it "reads ordinary XML as REXML does and leaves the rest to it" do
      documents = parts.reject { |name, _bytes| name.end_with?(".bin") }.values + ["<a x='1\n2' b:y=\"&lt;\" xmlns:b='u'>é\r\n&amp;<b:c/> </a >\n"]
      allow(Lesath::Package).to receive(:plain_xml).and_wrap_original { |original, bytes| @plain ? original.call(bytes) : nil }
      documents.each do |xml|
        @plain = true
        plain = Lesath::Package.plain_xml(xml.b)
        @plain = false
        expect(plain).to eq(Lesath::Package.xml(xml.b)).and(be_a(Lesath::Package::Element))
      end
      @plain = true
      ["<a><b></a></b>", "<a x='1' x='2'/>", "<a/><b/>", "<a>&b;</a>", "<b:a/>", "<a><!-- c --></a>", "<a>\u0001</a>", "<a>\xFF</a>", "<a", ""].each { |xml| expect(Lesath::Package.plain_xml(xml.b)).to be_nil, xml }
    end

    it "keeps everything around the cells when a value is edited" do
      written, book = saved(parts) { |edited| edited.set("Data", 2, 1, 46_000).set("Data", 1, 3, "typed").set("Data", 2, 2, nil).set("Data", 9, 1, "new") }
      expect(book.each_cell("Data").map { |row, column, cell| [row, column, cell.value] }).to include([2, 1, 46_000], [1, 3, "typed"], [9, 1, "new"])
      expect([[2, 1], [2, 2]].map { |row, column| book.number_format("Data", row, column) }).to eq(["mm-dd-yy", "yyyy\\-mm\\-dd"])
      %w[docProps/core.xml xl/theme/theme1.xml xl/styles.xml xl/printerSettings/printerSettings1.bin].each { |name| expect(written[name].b).to eq(parts[name].b), name }
      sheet = written["xl/worksheets/sheet1.xml"]
      expect(sheet).to include("<pane ySplit='1' topLeftCell='A2' state='frozen'/>", "<col min='1' max='1' width='24.5' customWidth='1'/>", "<mergeCell ref='A6:B7'/>", "<row r='1' ht='30' customHeight='1' x14ac:dyDescent='0.25'>",
                               "<row r='4' hidden='1'>", "<c r='B2' s='2'/>", "<c r='D2' s='3'/>", "<phoneticPr fontId='1'/>", "<rPh sb='0' eb='2'><t>トウキョウ</t></rPh>", "mc:Ignorable='x14ac'", "<hyperlink ref='A1' r:id='rId2'/>")
      expect(sheet).not_to include("<dimension", "<rPr>")
      expect(written["xl/worksheets/_rels/sheet1.xml.rels"]).to include("/xl/printerSettings/printerSettings1.bin", "https://example.com/a?b&amp;c", "External")
      expect(written["xl/workbook.xml"]).to include("date1904='1'", "state='hidden'", "<definedName name='rate'>Data!$B$2</definedName><", "calcId='191029' fullCalcOnLoad='1'", "<x15:thing/>")
      expect(written.keys).not_to include("xl/calcChain.xml", "xl/sharedStrings.xml")
    end

    it "writes the same file again when nothing changed" do
      written, book = saved(parts)
      expect(written["xl/worksheets/sheet1.xml"]).to include("<is><r><rPr><b/></rPr><t xml:space='preserve'>bold </t></r><r><t>&amp; plain</t></r></is>")
      Dir.mktmpdir do |dir|
        path = File.join(dir, "again.xlsx")
        Lesath.write(book, path)
        expect(Lesath::Package.read(path)).to eq(written.transform_values(&:b))
      end
    end

    it "gives edited cells a number format and keeps the rest of their style" do
      written, book = saved(parts) do |edited|
        edited.set("Data", 2, 1, Date.new(2026, 12, 25)).set("Data", 2, 2, 0.5, format: "0.0%").set("Data", 1, 1, Time.new(2026, 1, 2, 3, 4, 5.25))
        edited.set("Data", 2, 2, 0.5, format: "0.00%").set("Data", 3, 3, 1, format: "0.0%")
      end
      expect([[2, 1], [2, 2], [1, 1], [3, 3]].map { |row, column| book.number_format("Data", row, column) }).to eq(["mm-dd-yy", "0.00%", "yyyy-mm-dd hh:mm:ss", "0.0%"])
      expect([[2, 1], [2, 2], [1, 1]].map { |row, column| book.date("Data", row, column) }).to eq([Date.new(2026, 12, 25), nil, Time.new(2026, 1, 2, 3, 4, 5.25)])
      expect(book.cell("Data", 2, 1).value).to eq(Date.new(2026, 12, 25) - Date.new(1904, 1, 1))
      styles = written["xl/styles.xml"]
      expect(styles).to include("<font><b/></font>", "<numFmts count='3'>", "formatCode='yyyy\\-mm\\-dd'", "<numFmt numFmtId='166' formatCode='yyyy-mm-dd hh:mm:ss'/>", "<cellXfs count='8'>")
      expect(styles).to include("<xf numFmtId='14' applyNumberFormat='1'/>")
    end

    it "adds a name next to the ones that a file has" do
      written, book = saved(parts) { |edited| edited.define_name("tax", "=Data!$B$3", sheet: "Notes") }
      expect([book.defined_names, book.defined_names("Notes")]).to eq([{ "rate" => "=Data!$B$2" }, { "tax" => "=Data!$B$3" }])
      expect(written["xl/workbook.xml"]).to include("<definedNames><definedName name='rate'>Data!$B$2</definedName><definedName name='tax' localSheetId='1'>Data!$B$3</definedName></definedNames><calcPr calcId='191029' fullCalcOnLoad='1'/><extLst>", "<x15:thing/>")
    end

    it "sets the width of one column out of a range" do
      wide = parts.merge("xl/worksheets/sheet1.xml" => parts["xl/worksheets/sheet1.xml"].sub('min="1" max="1"', 'min="2" max="5" style="1"'))
      written, = saved(wide) { |book| book.set_column_width("Data", 3, 12).set_column_width("Data", 9, 30.5).set_column_width("Data", 1, 8).set_column_width("Data", 3, 14).set_column_width("Notes", 2, 20) }
      sheets = %w[1 2].map { |number| written["xl/worksheets/sheet#{number}.xml"] }
      expect(sheets.first.scan(/<col [^>]*/).map { |column| column.scan(/(?:min|max|width)='([^']*)'/).flatten }).to eq([%w[1 1 8.0], %w[2 2 24.5], %w[3 3 14.0], %w[4 5 24.5], %w[9 9 30.5]])
      expect(sheets.first.scan("style='1'").length).to eq(3)
      expect(sheets.first).to include("</sheetViews><sheetFormatPr defaultRowHeight='15' x14ac:dyDescent='0.25'/><cols>")
      expect(sheets.last).to include("<cols><col min='2' max='2' width='20.0' customWidth='1'/></cols><sheetData/>")
      expect { Lesath::Workbook.new.add_sheet("A").set_column_width("A", 0, 1) }.to raise_error(Lesath::Error, /range/)
      [-1, 256, "9", Float::NAN].each { |width| expect { Lesath::Workbook.new.add_sheet("A").set_column_width("A", 1, width) }.to raise_error(Lesath::Error, /width/) }
    end

    it "does not drop formatting on the way to ODS" do
      open_parts(parts) { |book, dir| expect { Lesath.write(book, File.join(dir, "book.ods"), format: :ods) }.to raise_error(Lesath::UnsupportedFeature) }
      plain = parts.merge("xl/worksheets/sheet1.xml" => parts["xl/worksheets/sheet2.xml"]).reject { |name, _| name.include?("_rels/sheet1") || name.include?("printerSettings") }
      open_parts(plain) { |book, dir| expect { Lesath.write(book, File.join(dir, "book.ods")) }.to raise_error(Lesath::UnsupportedFeature, /formatting/) }
    end

    it "still rejects content it would lose and data that does not fit together" do
      sheet = "xl/worksheets/sheet1.xml"; rels = "xl/worksheets/_rels/sheet1.xml.rels"; strings = "xl/sharedStrings.xml"
      cases = {
        "a form control" => [rels, ->(xml) { xml.sub("printerSettings\"", "ctrlProp\"") }, Lesath::UnsupportedFeature, /ctrlProp/],
        "a missing link" => [rels, ->(xml) { xml.sub("rId2", "rId9") }, Lesath::InvalidPackage, /relationship/],
        "a part outside the package" => [rels, ->(xml) { xml.sub("../printerSettings/", "../../../../etc/") }, Lesath::UnsupportedFeature, /part name/],
        "a data table" => [sheet, ->(xml) { xml.sub('<f ca="1">', '<f t="dataTable" ref="D3">') }, Lesath::UnsupportedFeature, /dataTable/],
        "an undefined shared formula" => [sheet, ->(xml) { xml.sub('<f t="shared" si="0"/>', '<f t="shared" si="1"/>') }, Lesath::InvalidPackage, /not defined/],
        "an undefined style" => [sheet, ->(xml) { xml.sub('s="3"', 's="4"') }, Lesath::InvalidPackage, /style/],
        "an undefined string" => [sheet, ->(xml) { xml.sub("<v>3</v>", "<v>4</v>") }, Lesath::InvalidPackage, /shared string/],
        "an unknown error" => [sheet, ->(xml) { xml.sub("<v>#DIV/0!", "<v>#OOPS!") }, Lesath::InvalidPackage, /error/],
        "a string with a loose edge" => [strings, ->(xml) { xml.sub("<t>Date", "<t> Date") }, Lesath::UnsupportedFeature, /preserve/],
        "a DTD in a kept part" => ["xl/theme/theme1.xml", ->(xml) { xml.sub("<a:theme", "<!DOCTYPE a><a:theme") }, Lesath::InvalidPackage, /DTD/]
      }
      aggregate_failures do
        cases.each do |label, (name, edit, error, message)|
          expect { open_parts(parts.merge(name => edit.call(parts[name]))) { nil } }.to raise_error(error, message), label
        end
      end
    end

    describe "drawings, comments, and tables" do
      let(:kept) do
        { "xl/drawings/drawing1.xml" => %(<xdr:wsDr xmlns:xdr="urn:xdr"/>), "xl/drawings/drawing2.xml" => %(<xdr:wsDr xmlns:xdr="urn:xdr"/>),
          "xl/drawings/_rels/drawing1.xml.rels" => relationships(["rId1", "#{rel}/chart", "../charts/chart1.xml"], ["rId2", "#{rel}/image", "../media/image1.png"], ["rId3", "#{rel}/hyperlink", "#Notes!A1"]),
          "xl/drawings/_rels/drawing2.xml.rels" => relationships(["rId1", "#{rel}/image", "../media/image1.png"]),
          "xl/drawings/vmlDrawing1.vml" => "<xml><br></xml>", "xl/charts/chart1.xml" => %(<c:chart xmlns:c="urn:c"/>), "xl/media/image1.png" => "\x89PNG\xFF".b,
          "xl/comments1.xml" => %(<comments xmlns="#{main}"/>), "xl/tables/table1.xml" => %(<table xmlns="#{main}" id="1" name="T" ref="A1:B3"><tableColumns count="2"><tableColumn id="1" name="Date"/><tableColumn id="2" name="two  spaces"/></tableColumns></table>) }
      end
      let(:drawn_parts) do
        types = { "drawings/drawing1.xml" => "application/vnd.openxmlformats-officedocument.drawing+xml", "drawings/drawing2.xml" => "application/vnd.openxmlformats-officedocument.drawing+xml",
                  "charts/chart1.xml" => "application/vnd.openxmlformats-officedocument.drawingml.chart+xml", "comments1.xml" => "#{spreadsheet}.comments+xml", "tables/table1.xml" => "#{spreadsheet}.table+xml" }
        overrides = types.map { |part, type| %(<Override PartName="/xl/#{part}" ContentType="#{type}"/>) }.join
        defaults = %(<Default Extension="png" ContentType="image/png"/><Default Extension="vml" ContentType="application/vnd.openxmlformats-officedocument.vmlDrawing"/>)
        parts.merge(kept,
                    "[Content_Types].xml" => parts["[Content_Types].xml"].sub("</Types>", "#{defaults}#{overrides}</Types>"),
                    "xl/worksheets/sheet1.xml" => parts["xl/worksheets/sheet1.xml"].sub("</worksheet>", %(<drawing r:id="rId3"/><legacyDrawing r:id="rId4"/><tableParts count="1"><tablePart r:id="rId6"/></tableParts></worksheet>)),
                    "xl/worksheets/sheet2.xml" => %(<worksheet xmlns="#{main}" xmlns:r="#{rel}"><sheetData/><drawing r:id="rId1"/></worksheet>),
                    "xl/worksheets/_rels/sheet2.xml.rels" => relationships(["rId1", "#{rel}/drawing", "../drawings/drawing2.xml"]),
                    "xl/worksheets/_rels/sheet1.xml.rels" => parts["xl/worksheets/_rels/sheet1.xml.rels"].sub("</Relationships>", relationships(
                      ["rId3", "#{rel}/drawing", "../drawings/drawing1.xml"], ["rId4", "#{rel}/vmlDrawing", "../drawings/vmlDrawing1.vml"], ["rId5", "#{rel}/comments", "../comments1.xml"], ["rId6", "#{rel}/table", "../tables/table1.xml"]
                    )[/<Relationship .*/m]))
      end

      it "keeps them as they were" do
        written, book = saved(drawn_parts) { |edited| edited.set("Data", 2, 1, 46_000) }
        expect(book.cell("Data", 2, 1).value).to eq(46_000)
        kept.each { |name, bytes| expect(written[name].b).to eq(bytes.b), name }
        expect(written["xl/worksheets/sheet1.xml"]).to include("<drawing r:id='rId3'/>", "<tablePart r:id='rId6'/>")
        expect(written["xl/worksheets/_rels/sheet1.xml.rels"]).to include("/xl/drawings/drawing1.xml", "/xl/tables/table1.xml", "/xl/comments1.xml")
        expect(written["[Content_Types].xml"]).to include("/xl/media/image1.png").and(satisfy { |xml| !xml.include?("/xl/drawings/_rels") })
      end

      it "does not write a table whose header cells differ from its columns" do
        expect { saved(drawn_parts) { |book| book.set("Data", 1, 2, "Total") } }.to raise_error(Lesath::UnsupportedFeature, /header of a table: B1/)
        drawn_parts["xl/tables/table1.xml"] = drawn_parts["xl/tables/table1.xml"].sub("ref=", 'headerRowCount="0" ref=')
        expect(saved(drawn_parts) { |book| book.set("Data", 1, 2, "Total") }.last.cell("Data", 1, 2).value).to eq("Total")
      end

      it "rejects parts that a drawing uses but Lesath does not know" do
        drawn_parts["xl/drawings/_rels/drawing1.xml.rels"] = relationships(["rId1", "#{rel}/package", "../charts/chart1.xml"])
        expect { open_parts(drawn_parts) { nil } }.to raise_error(Lesath::UnsupportedFeature, /package/)
      end
    end

    describe "array formulas" do
      let(:metadata) { %(<metadata xmlns="#{main}"><metadataTypes count="1"><metadataType name="XLDAPR"/></metadataTypes><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>) }
      let(:array_parts) do
        cells = %(<row r="7"><c r="A7" cm="1"><f t="array" ref="A7:A8">_xlfn._xlws.SORT(B1:B2)</f><v>1</v></c><c r="B7" t="str"><f t="array" aca="1" ref="B7" ca="1">A1&amp;B1:B2</f><v>x</v></c></row><row r="8"><c r="A8"><v>2</v></c></row></sheetData>)
        parts.merge("xl/metadata.xml" => metadata,
                    "[Content_Types].xml" => parts["[Content_Types].xml"].sub("</Types>", %(<Override PartName="/xl/metadata.xml" ContentType="#{spreadsheet}.sheetMetadata+xml"/></Types>)),
                    "xl/_rels/workbook.xml.rels" => parts["xl/_rels/workbook.xml.rels"].sub("</Relationships>", %(<Relationship Id="rId9" Type="#{rel}/sheetMetadata" Target="metadata.xml"/></Relationships>)),
                    "xl/worksheets/sheet1.xml" => parts["xl/worksheets/sheet1.xml"].sub("</sheetData>", cells))
      end

      it "keeps their ranges until the formula changes" do
        written, book = saved(array_parts) { |edited| edited.set("Data", 7, 1, 5, formula: edited.cell("Data", 7, 1).formula) }
        expect([[7, 1], [7, 2], [8, 1]].map { |row, column| book.cell("Data", row, column).to_h.values }).to eq([[5, "=SORT(B1:B2)"], ["x", "=A1&B1:B2"], [2, nil]])
        expect(written["xl/worksheets/sheet1.xml"]).to include("<c r='A7' cm='1'><f t='array' ref='A7:A8'>_xlfn._xlws.SORT(B1:B2)</f><v>5</v></c>", "<c r='B7' t='str'><f t='array' ref='B7'>")
        expect(written["xl/metadata.xml"]).to eq(metadata)
        expect(written["xl/_rels/workbook.xml.rels"]).to include("sheetMetadata")

        written, = saved(array_parts) { |edited| edited.set("Data", 7, 1, 5, formula: "=SUM(B1:B2)") }
        expect(written["xl/worksheets/sheet1.xml"]).to include("<c r='A7'><f>SUM(B1:B2)</f><v>5</v></c>")
      end

      it "tells their size and changes it with the results" do
        written, book = saved(array_parts) do |edited|
          expect([[7, 1], [7, 2], [8, 1], [2, 3]].map { |row, column| edited.array_size("Data", row, column) }).to eq([[2, 1], [1, 1], nil, nil])
          edited.set("Data", 7, 1, 5, formula: "=SORT(B1:B2)", array: [3, 1]).set("Data", 7, 2, "x", formula: "=A1&B1:B2", array: [2, 1]).set("Data", 7, 3, 1, formula: "=B1:B2", array: [2, 1])
        end
        expect(written["xl/worksheets/sheet1.xml"]).to include("<c r='A7' cm='1'><f t='array' ref='A7:A9'>", "<c r='B7' t='str'><f t='array' ref='B7:B8'>", "<c r='C7' cm='1'><f t='array' ref='C7:C8'>")
        expect(written["xl/metadata.xml"]).to eq(metadata)
        expect(book.array_size("Data", 7, 1)).to eq([3, 1])
      end

      it "rejects broken ones" do
        { 'ref="A7:A8"' => 'ref="A7:A6"', 'cm="1"' => 'cm="2"', 'ref="A7:A8"' => 'ref="A8:A9"', ' ref="B7"' => "", 't="array" ref="A7:A8"' => "" }.each do |from, to|
          broken = array_parts.merge("xl/worksheets/sheet1.xml" => array_parts["xl/worksheets/sheet1.xml"].sub(from, to))
          expect { open_parts(broken) { nil } }.to raise_error(Lesath::Error), from
        end
      end
    end

    it "limits the text that repeated strings and formulas unfold to" do
      stub_const("Lesath::Package::MAX_TOTAL", 60_000)
      long = parts.merge("xl/sharedStrings.xml" => parts["xl/sharedStrings.xml"].sub("Date", "x" * 20_000))
      open_parts(long) { |book| expect(book.cell("Data", 1, 1).value.length).to eq(20_000) }
      repeated = long["xl/worksheets/sheet1.xml"].gsub("<v>1</v></c><c r=\"C1\"", "<v>0</v></c><c r=\"C1\"").sub("<v>2</v>", "<v>0</v>").sub("<v>3</v>", "<v>0</v>")
      expect { open_parts(long.merge("xl/worksheets/sheet1.xml" => repeated)) { nil } }.to raise_error(Lesath::InvalidPackage, /repeated text/)
    end

    it "moves the relative parts of a shared formula and nothing that only looks like one" do
      { ["SUM(A1:B2)", 1, 0] => "SUM(A2:B3)", ["SUM(A:B)+SUM($1:2)", 1, 1] => "SUM(B:C)+SUM($1:3)", ["'A1 b''s'!A1+Sheet1!B2", 1, 1] => "'A1 b''s'!B2+Sheet1!C3",
        ["LOG10(A1)+1E5+XFE1+A1.b", 1, 0] => "LOG10(A2)+1E5+XFE1+A1.b", ['IF(A1="x""A1",A1)', 1, 0] => 'IF(A2="x""A1",A2)', ["A1", 0, -1] => "#REF!" }.each do |(text, rows, columns), expected|
        expect(Lesath::XLSX.move_formula(text, rows, columns)).to eq(expected)
      end
    end
  end
end
