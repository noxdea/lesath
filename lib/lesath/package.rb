# frozen_string_literal: true

require "tempfile"

module Lesath
  module Package
    MAX_PART = 20 * 1024 * 1024
    MAX_TOTAL = 50 * 1024 * 1024
    MAX_ENTRIES = 256
    XML = "http://www.w3.org/XML/1998/namespace"
    ENTITIES = {"amp;" => "&", "lt;" => "<", "gt;" => ">", "quot;" => '"', "apos;" => "'"}.freeze
    ESCAPES = {"&" => "&amp;", "<" => "&lt;", ">" => "&gt;", '"' => "&quot;", "'" => "&apos;",
               "\r" => "&#13;", "\n" => "&#10;", "\t" => "&#9;"}.freeze
    DECLARATION = "<?xml version='1.0' encoding='UTF-8'?>"

    def self.read(path)
      Zip::File.open(path) do |zip|
        raise InvalidPackage, "too many ZIP entries" if zip.entries.length > MAX_ENTRIES

        parts = {}
        total = 0
        zip.entries.each do |entry|
          name = entry.name
          raise InvalidPackage, "unsafe ZIP path" if name.start_with?("/") || name.include?("\\") || name.split("/").include?("..") || name.include?("\0")
          raise InvalidPackage, "duplicate ZIP part: #{name}" if parts.key?(name)
          raise InvalidPackage, "ZIP entry is not a file: #{name}" unless entry.file?
          raise InvalidPackage, "encrypted ZIP entry" if (entry.gp_flags & 1) != 0
          raise InvalidPackage, "ZIP part too large" if entry.size > MAX_PART || total + entry.size > MAX_TOTAL
          raise InvalidPackage, "suspicious ZIP compression" if entry.compressed_size.positive? && entry.size > entry.compressed_size * 1_000

          bytes = entry.get_input_stream { |input| input.read(MAX_PART + 1) }.to_s
          raise InvalidPackage, "ZIP part too large" if bytes.bytesize > MAX_PART
          raise InvalidPackage, "ZIP part is corrupt: #{name}" if Zlib.crc32(bytes) != entry.crc

          total += bytes.bytesize
          raise InvalidPackage, "ZIP package too large" if total > MAX_TOTAL
          parts[name] = bytes
        end
        parts
      end
    rescue Zip::Error, Zlib::Error, SystemCallError => error
      raise InvalidPackage, "cannot read package: #{error.message}"
    end

    def self.write(parts, path, first_stored: nil)
      raise Error, "target already exists: #{path}" if File.exist?(path)

      target = File.expand_path(path)
      Tempfile.create([".lesath-", ".tmp"], File.dirname(target)) do |file|
        file.close
        Zip::OutputStream.open(file.path) do |zip|
          parts.each do |name, bytes|
            zip.put_next_entry(name, nil, nil, first_stored == name ? Zip::Entry::STORED : Zip::Entry::DEFLATED)
            zip.write(bytes)
          end
        end
        read(file.path) # An output must satisfy the same ZIP limits as an input.
        publish(file.path, target)
      end
      path
    rescue Errno::EEXIST
      raise Error, "target already exists: #{path}"
    end

    def self.publish(source, target)
      return copy_exclusively(source, target) if Gem.win_platform?

      File.chmod(0o666 & ~File.umask, source) # Tempfile creates it private to the user.
      File.link(source, target)
    rescue Errno::EPERM, Errno::ENOTSUP, Errno::EOPNOTSUPP, Errno::ENOSYS # FAT and some network volumes have no hard links.
      copy_exclusively(source, target)
    end

    def self.copy_exclusively(source, target)
      created = completed = false
      File.open(target, File::WRONLY | File::CREAT | File::EXCL) do |output|
        created = true
        IO.copy_stream(source, output)
        output.flush
        output.fsync
      end
      completed = true
    ensure
      File.unlink(target) if created && !completed && File.file?(target)
    end

    # A parsed element. Children are Elements and Strings in document order, and
    # attributes are keyed by [namespace, name] with "" for unprefixed ones.
    Element = Struct.new(:qualified_name, :namespace, :name, :attributes, :namespaces, :children) do
      def [](namespace, name) = attributes[[namespace, name]]
      def elements = children.grep(Element)
      def text = children.grep(String).join
    end

    def self.xml(bytes)
      bytes = utf8(bytes)
      raise InvalidPackage, "XML DTD is not supported" if bytes.match?(/<!\s*(?:DOCTYPE|ENTITY)/i)

      parser = REXML::Parsers::BaseParser.new(bytes)
      root = nil
      open_elements = []
      scopes = [Scope.new({"" => "", "xml" => XML}, {}, {})]
      loop do
        type, value, raw_attributes = parser.pull
        case type
        when :start_element
          raise InvalidPackage, "multiple XML root elements" if root && open_elements.empty?

          scopes << declare_namespaces(raw_attributes, scopes.last)
          element = build_element(value, raw_attributes, scopes.last)
          open_elements.empty? ? root = element : open_elements.last.children << element
          open_elements << element
        when :end_element
          open_elements.pop
          scopes.pop
        when :text
          next if open_elements.empty?
          raise InvalidPackage, "invalid XML text" if value.include?("]]>")

          open_elements.last.children << unescape(value.include?("\r") ? value.gsub(/\r\n?/, "\n") : value)
        when :end_document
          raise InvalidPackage, "unclosed XML element" unless open_elements.empty?
          break
        when :xmldecl then next
        when :cdata then raise UnsupportedFeature, "CDATA or split XML text is not supported"
        else
          raise UnsupportedFeature, open_elements.empty? ? "unsupported XML prolog content" : "unsupported XML content"
        end
      end
      root or raise InvalidPackage, "empty XML part"
    rescue REXML::ParseException, EncodingError, ArgumentError => error
      raise InvalidPackage, "invalid XML: #{error.message}"
    end

    # The DTD check reads bytes, so a UTF-16 part has to be converted before it.
    def self.utf8(bytes)
      return bytes unless bytes.start_with?("\xFF\xFE".b, "\xFE\xFF".b)

      bytes.dup.force_encoding(Encoding::UTF_16).encode(Encoding::UTF_8).sub(/\A(<\?xml[^>]*?)\s+encoding\s*=\s*(["'])[^"']*\2/, '\1')
    end

    # Namespaces by prefix, and the [namespace, name] pair of each name already
    # resolved with them: a sheet repeats a handful of names for every cell.
    Scope = Struct.new(:namespaces, :elements, :attributes) do
      def element(name) = elements[name] ||= resolve(name, namespaces.fetch(""))
      def attribute(name) = attributes[name] ||= resolve(name, "")

      private

      def resolve(name, default)
        prefix, separator, local = name.partition(":")
        separator.empty? ? [default, name] : [namespaces.fetch(prefix), local]
      end
    end

    def self.declare_namespaces(raw_attributes, scope)
      declared = raw_attributes.select { |name, _value| name.start_with?("xmlns") && name.match?(/\Axmlns(?::|\z)/) }
      return scope if declared.empty?

      namespaces = declared.to_h { |name, value| [name.delete_prefix("xmlns").delete_prefix(":"), unescape(value)] }
      Scope.new(scope.namespaces.merge(namespaces), {}, {})
    end

    def self.build_element(qualified_name, raw_attributes, scope)
      attributes = {}
      raw_attributes.each do |key, value|
        raise InvalidPackage, "invalid XML attribute" if value.include?("<")
        next if key == "xmlns" || key.start_with?("xmlns:")

        value = value.gsub(/\r\n|[\r\n\t]/, " ") if value.match?(/[\r\n\t]/)
        attributes[scope.attribute(key)] = unescape(value)
      end
      namespace, name = scope.element(qualified_name)
      Element.new(qualified_name, namespace, name, attributes, scope.namespaces, [])
    end

    def self.unescape(text)
      if text.include?("&")
        text = text.gsub(/&([^;&]*;)?/) do
          reference = Regexp.last_match(1)
          case reference
          when /\A#(\d{1,7});\z/ then [Integer(Regexp.last_match(1), 10)].pack("U")
          when /\A#x(\h{1,6});\z/ then [Integer(Regexp.last_match(1), 16)].pack("U")
          else ENTITIES.fetch(reference) { raise InvalidPackage, "undefined XML entity: &#{reference}" }
          end
        end
      end
      raise InvalidPackage, "invalid XML character" if !text.valid_encoding? || text.match?(Workbook::INVALID_XML)

      text
    end

    def self.escape(text) = text.gsub(/[&<>"'\r]/, ESCAPES)

    # A parser turns a literal tab or line break inside an attribute into a space.
    def self.escape_attribute(text) = text.gsub(/[&<>"'\r\n\t]/, ESCAPES)

    def self.check(element, namespace, name, attributes: [], children: [], text: false)
      raise UnsupportedFeature, "unexpected XML element: #{element.qualified_name}" unless element.namespace == namespace && element.name == name

      element.attributes.each_key do |key|
        raise UnsupportedFeature, "unsupported attribute: #{key.last}" unless attributes.include?(key)
      end
      element.children.each do |child|
        if child.is_a?(String)
          raise UnsupportedFeature, "unexpected XML text" if !text && !child.strip.empty?
        elsif children.none? { |allowed| allowed[1] == child.name && allowed[0] == child.namespace }
          raise UnsupportedFeature, "unsupported XML element: #{child.qualified_name}"
        end
      end
      element
    end

    # Writes a parsed element back, inside an element that declares +scope+.
    def self.markup(element, scope = {"" => ""})
      content = element.children.map { |child| child.is_a?(String) ? escape(child) : markup(child, element.namespaces) }.join
      tag = open_tag(element, scope)
      content.empty? ? "#{tag.chop}/>" : "#{tag}#{content}</#{element.qualified_name}>"
    end

    def self.open_tag(element, scope = {"" => ""})
      declarations = element.namespaces.reject { |prefix, uri| prefix == "xml" || scope[prefix] == uri }
      declarations = declarations.map { |prefix, uri| " xmlns#{":#{prefix}" unless prefix.empty?}='#{escape_attribute(uri)}'" }
      "<#{element.qualified_name}#{declarations.join}#{attribute_markup(element, element.attributes)}>"
    end

    def self.attribute_markup(element, attributes)
      attributes.map do |(namespace, name), value|
        prefix = element.namespaces.find { |key, uri| uri == namespace && !key.empty? }.first unless namespace.empty?
        " #{"#{prefix}:" if prefix}#{name}='#{escape_attribute(value)}'"
      end.join
    end

    def self.render(root)
      document = REXML::Document.new
      document << REXML::XMLDecl.new("1.0", "UTF-8")
      document.add_element(root)
      document.to_s
    end
  end
end
