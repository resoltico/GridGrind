package dev.erst.gridgrind.cli.io;

import dev.erst.gridgrind.core.discovery.Recipe;
import dev.erst.gridgrind.engine.runtime.WindowsCliFiles;
import java.io.ByteArrayInputStream;
import java.io.IOException;
import java.nio.file.AtomicMoveNotSupportedException;
import java.nio.file.FileAlreadyExistsException;
import java.nio.file.FileVisitResult;
import java.nio.file.Files;
import java.nio.file.LinkOption;
import java.nio.file.Path;
import java.nio.file.SimpleFileVisitor;
import java.nio.file.attribute.BasicFileAttributes;
import java.util.Objects;

/** Publishes one complete recipe workspace without traversing caller-controlled child paths. */
public final class RecipeWorkspacePublisher {
  private final WorkspaceMover workspaceMover;
  private final StageCleaner stageCleaner;

  RecipeWorkspacePublisher(WorkspaceMover workspaceMover) {
    this(workspaceMover, RecipeWorkspacePublisher::deleteStage);
  }

  RecipeWorkspacePublisher(WorkspaceMover workspaceMover, StageCleaner stageCleaner) {
    this.workspaceMover = Objects.requireNonNull(workspaceMover, "workspaceMover must not be null");
    this.stageCleaner = Objects.requireNonNull(stageCleaner, "stageCleaner must not be null");
  }

  /**
   * Stages the request and assets privately, then atomically publishes one new workspace directory.
   */
  public static Path publish(Recipe recipe, Path workspace, byte[] requestBytes)
      throws IOException {
    if (WindowsCliFiles.applies(workspace)) {
      return publishOnWindows(recipe, workspace, requestBytes);
    }
    return new RecipeWorkspacePublisher(RecipeWorkspacePublisher::moveAtomically)
        .publishWorkspace(recipe, workspace, requestBytes);
  }

  private static Path publishOnWindows(Recipe recipe, Path workspace, byte[] requestBytes)
      throws IOException {
    Path absolute = workspace.toAbsolutePath().normalize();
    requireFileName(workspace, absolute);
    try {
      return WindowsCliFiles.publishDirectory(
          workspace,
          writer -> {
            RecipeAssetMaterializer.copyAssets(recipe, writer::write);
            writer.write(recipe.requestFileName(), new ByteArrayInputStream(requestBytes));
          });
    } catch (FileAlreadyExistsException exception) {
      throw new RecipeWorkspacePublicationException(
          "Workspace already exists: " + absolute, exception);
    } catch (java.nio.file.NoSuchFileException exception) {
      throw new RecipeWorkspacePublicationException(
          "Workspace parent does not exist: " + absolute.getParent(), exception);
    } catch (AtomicMoveNotSupportedException exception) {
      throw unsupportedParent(absolute, exception);
    } catch (java.nio.file.FileSystemException exception) {
      throw new RecipeWorkspacePublicationException(
          "Workspace could not be published: " + absolute + "; " + exception.getReason(),
          exception);
    }
  }

  Path publishWorkspace(Recipe recipe, Path workspace, byte[] requestBytes) throws IOException {
    Objects.requireNonNull(recipe, "recipe must not be null");
    Objects.requireNonNull(workspace, "workspace must not be null");
    Objects.requireNonNull(requestBytes, "requestBytes must not be null");
    Path target = normalizedTarget(workspace);
    requireAbsent(target);
    Path stage = Files.createTempDirectory(target.getParent(), ".gridgrind-recipe-stage-");
    java.io.Closeable stageCleanup = () -> stageCleaner.delete(stage);
    try (stageCleanup) {
      RecipeAssetMaterializer.copyToStaging(recipe, stage);
      Files.write(stage.resolve(recipe.requestFileName()), requestBytes);
      workspaceMover.move(stage, target);
      return target;
    } catch (FileAlreadyExistsException exception) {
      throw new RecipeWorkspacePublicationException(
          "Workspace already exists: " + target, exception);
    } catch (AtomicMoveNotSupportedException exception) {
      throw unsupportedParent(target, exception);
    }
  }

  private static RecipeWorkspacePublicationException unsupportedParent(
      Path target, AtomicMoveNotSupportedException exception) {
    return new RecipeWorkspacePublicationException(
        "Workspace parent does not support atomic recipe publication: "
            + target.getParent()
            + "; "
            + exception.getReason(),
        exception);
  }

  static void moveAtomically(Path source, Path target) throws IOException {
    CliPublicationPrimitives.createDirectory(source, target);
  }

  private static Path normalizedTarget(Path workspace) throws IOException {
    Path authored = workspace.toAbsolutePath().normalize();
    Path fileName = requireFileName(workspace, authored);
    Path parent =
        Objects.requireNonNull(
            authored.getParent(), "an absolute non-root workspace path must have a parent");
    try {
      return parent.toRealPath().resolve(fileName);
    } catch (java.nio.file.NoSuchFileException exception) {
      throw new RecipeWorkspacePublicationException(
          "Workspace parent does not exist: " + parent, exception);
    }
  }

  private static Path requireFileName(Path workspace, Path absolute) throws IOException {
    Path fileName = absolute.getFileName();
    if (fileName == null) {
      throw new RecipeWorkspacePublicationException(
          "Workspace must name a new directory beneath an existing parent: " + workspace);
    }
    return fileName;
  }

  private static void requireAbsent(Path target) throws RecipeWorkspacePublicationException {
    if (Files.exists(target, LinkOption.NOFOLLOW_LINKS)) {
      throw new RecipeWorkspacePublicationException("Workspace already exists: " + target);
    }
  }

  private static void deleteStage(Path stage) throws IOException {
    if (!Files.exists(stage, LinkOption.NOFOLLOW_LINKS)) {
      return;
    }
    Files.walkFileTree(
        stage,
        new SimpleFileVisitor<>() {
          @Override
          public FileVisitResult visitFile(Path file, BasicFileAttributes attributes)
              throws IOException {
            Files.delete(file);
            return FileVisitResult.CONTINUE;
          }

          @Override
          public FileVisitResult postVisitDirectory(Path directory, IOException exception)
              throws IOException {
            Files.delete(directory);
            return FileVisitResult.CONTINUE;
          }
        });
  }

  /** Moves one staged directory to its final workspace path. */
  @FunctionalInterface
  interface WorkspaceMover {
    /** Moves one stage directory atomically when the local filesystem supports it. */
    void move(Path source, Path target) throws IOException;
  }

  /** Releases one private recipe stage after publication or a failed attempt. */
  @FunctionalInterface
  interface StageCleaner {
    /** Deletes the owned stage without redefining any caller-owned workspace path. */
    void delete(Path stage) throws IOException;
  }
}
