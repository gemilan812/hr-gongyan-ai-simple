// PDFKit extracts text locally. Vision handles images and scanned PDF pages.
#import <Foundation/Foundation.h>
#import <Vision/Vision.h>
#import <ImageIO/ImageIO.h>
#import <PDFKit/PDFKit.h>

static NSString *recognize(CGImageRef image, int orientation) {
  if (!image) return @"";
  VNRecognizeTextRequest *request = [VNRecognizeTextRequest new];
  request.recognitionLevel = VNRequestTextRecognitionLevelAccurate;
  request.recognitionLanguages = @[@"zh-Hans", @"en-US"];
  request.usesLanguageCorrection = YES;
  VNImageRequestHandler *handler = [[VNImageRequestHandler alloc] initWithCGImage:image
    orientation:(CGImagePropertyOrientation)orientation options:@{}];
  if (![handler performRequests:@[request] error:NULL]) return @"";
  NSMutableArray *lines = [NSMutableArray array];
  for (VNRecognizedTextObservation *entry in request.results) {
    NSString *text = [entry topCandidates:1].firstObject.string;
    if (text.length) [lines addObject:text];
  }
  return [lines componentsJoinedByString:@"\n"];
}

static NSString *scanImage(NSData *input) {
  CGImageSourceRef source = CGImageSourceCreateWithData((__bridge CFDataRef)input, NULL);
  if (!source) return @"";
  NSDictionary *options = @{
    (__bridge NSString *)kCGImageSourceCreateThumbnailFromImageAlways: @YES,
    (__bridge NSString *)kCGImageSourceCreateThumbnailWithTransform: @YES,
    (__bridge NSString *)kCGImageSourceThumbnailMaxPixelSize: @3100,
    (__bridge NSString *)kCGImageSourceShouldCacheImmediately: @YES
  };
  CGImageRef frame = CGImageSourceCreateThumbnailAtIndex(source, 0, (__bridge CFDictionaryRef)options);
  CFRelease(source);
  if (!frame) return @"";
  NSString *text = recognize(frame, 1);
  CGImageRelease(frame);
  return text;
}

static NSString *scanPage(PDFPage *page) {
  CGRect bounds = [page boundsForBox:kPDFDisplayBoxCropBox];
  double largest = MAX(bounds.size.width, bounds.size.height);
  if (!isfinite(largest) || largest <= 0) return @"";
  double scale = 2200.0 / largest;
  size_t width = (size_t)ceil(MAX(1, bounds.size.width * scale));
  size_t height = (size_t)ceil(MAX(1, bounds.size.height * scale));
  CGColorSpaceRef color = CGColorSpaceCreateDeviceRGB();
  CGContextRef context = CGBitmapContextCreate(NULL, width, height, 8, 0, color, (CGBitmapInfo)kCGImageAlphaPremultipliedLast);
  CGColorSpaceRelease(color);
  if (!context) return @"";
  CGContextSetRGBFillColor(context, 1, 1, 1, 1);
  CGContextFillRect(context, CGRectMake(0, 0, width, height));
  CGContextScaleCTM(context, scale, scale);
  CGContextTranslateCTM(context, -bounds.origin.x, -bounds.origin.y);
  [page drawWithBox:kPDFDisplayBoxCropBox toContext:context];
  CGImageRef image = CGBitmapContextCreateImage(context);
  CGContextRelease(context);
  NSString *text = recognize(image, 1);
  if (image) CGImageRelease(image);
  return text;
}

static NSDictionary *readPDF(NSData *input) {
  PDFDocument *document = [[PDFDocument alloc] initWithData:input];
  if (!document || document.isLocked) return @{@"parts": @[], @"warning": @"PDF 无法打开或需要密码。可以补录供 AI 参考的摘录。"};
  NSUInteger pageCap = MIN(document.pageCount, 160);
  NSUInteger ocr = 0;
  NSUInteger totalChars = 0;
  BOOL partial = document.pageCount > pageCap;
  NSMutableArray *parts = [NSMutableArray array];
  for (NSUInteger index = 0; index < pageCap; index++) {
    @autoreleasepool {
      PDFPage *page = [document pageAtIndex:index];
      NSString *text = [page.string stringByTrimmingCharactersInSet:NSCharacterSet.whitespaceAndNewlineCharacterSet];
      BOOL viaOCR = !text.length;
      if (viaOCR && ocr < 24) {
        ocr++;
        text = scanPage(page);
      }
      if (text.length) {
        NSUInteger take = MIN(text.length, 132000 - totalChars);
        if (take < text.length) {
          if (take > 0 && CFStringIsSurrogateHighCharacter([text characterAtIndex:take - 1])) take--;
          partial = YES;
        }
        NSString *location = [NSString stringWithFormat:@"第 %lu 页%@", (unsigned long)index + 1, viaOCR ? @" · OCR" : @""];
        if (take) [parts addObject:@{@"location": location, @"text": [text substringToIndex:take]}];
        totalChars += take;
        if (totalChars >= 132000) {
          if (index + 1 < document.pageCount) partial = YES;
          break;
        }
      } else {
        partial = YES;
      }
    }
  }
  return @{@"parts": parts, @"warning": parts.count ? (partial ? @"PDF 部分页面未提取，引用前请核对原件。" : @"") : @"PDF 未提取到文字，可以补录摘录。"};
}

int main(int argc, const char *argv[]) {
  @autoreleasepool {
    NSData *input = [[NSFileHandle fileHandleWithStandardInput] readDataToEndOfFile];
    NSDictionary *output;
    if (argc > 1 && !strcmp(argv[1], "pdf")) {
      output = readPDF(input);
    } else {
      NSString *text = scanImage(input);
      output = text.length ? @{@"parts": @[@{@"location": @"图片 OCR", @"text": text}], @"warning": @"请核对图片 OCR 识别文字。"}
                            : @{@"parts": @[], @"warning": @"图片未识别到文字，可以补录供 AI 参考的摘录。"};
    }
    NSData *json = [NSJSONSerialization dataWithJSONObject:output options:0 error:nil];
    if (!json) return 1;
    [[NSFileHandle fileHandleWithStandardOutput] writeData:json];
    return 0;
  }
}
