# frozen_string_literal: true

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

  it "requires a cached scalar for imported XLSX formulas" do
    Dir.mktmpdir do |dir|
      path = File.join(dir, "book.xlsx")
      book = Lesath::Workbook.new.add_sheet("S")
      book.set("S", 1, 1, "cached", formula: '="text"')
      Lesath.write(book, path)
      Zip::File.open(path) do |zip|
        entry = zip.find_entry("xl/worksheets/sheet1.xml")
        xml = entry.get_input_stream { |input| input.read }.sub(/<v>cached<\/v>/, "")
        zip.get_output_stream(entry.name) { |stream| stream.write(xml) }
      end
      expect { Lesath.read(path) }.to raise_error(Lesath::UnsupportedFeature, /cached value/)
    end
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
      expect { Lesath.read(path) }.to raise_error(Lesath::InvalidPackage, /corrupt/)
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
end
